// A pivot field sorted by the values of one item of the field on the other axis (one column of the report): the order
// it gives, the item a refresh leaves it on, and the edits that end it.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <iterator>
#include <limits>
#include <memory>
#include <string>
#include <vector>

#include "formulon_c_pivot_test_helpers.h"
#include "pivot/field_remap.h"
#include "pivot/pivot_table.h"

namespace {

using Texts = std::vector<std::string>;

constexpr std::size_t kPivot = 0U;
constexpr std::size_t kRegionField = 0U;
constexpr std::size_t kKindField = 1U;

struct SourceRow {
  const char* region;
  const char* kind;
  double amount;
};

// The regions stand in another order by label, by total, and by the amounts of P, Q and R: by Q it is North, South,
// East, by R East, South, North.
const std::vector<SourceRow> kRows = {{"North", "P", 3},  {"South", "P", 25}, {"East", "P", 12},
                                      {"North", "Q", 30}, {"South", "Q", 20}, {"East", "Q", 10},
                                      {"North", "R", 4},  {"South", "R", 9},  {"East", "R", 14}};

std::vector<SourceRow> RowsWithout(const std::string& kind) {
  std::vector<SourceRow> out;
  for (const SourceRow& row : kRows) {
    if (row.kind != kind) {
      out.push_back(row);
    }
  }
  return out;
}

struct Book {
  WorkbookGuard wb;
  std::uint32_t cache = 0;
  std::size_t sheet = 0;

  formulon::pivot::PivotTable& table() const {
    return *wb.handle->workbook().sheet(sheet).mutable_pivot_tables()[kPivot];
  }
};

void WriteSource(const Book& book, const std::vector<SourceRow>& rows, const char* kind_header) {
  const char* const header[] = {"Region", kind_header, "Amount"};
  for (std::uint32_t c = 0; c < 3U; ++c) {
    ASSERT_EQ(fm_sheet_set_text(book.wb.handle, 0U, 0U, c, header[c]), 0);
  }
  for (std::uint32_t r = 0; r < rows.size(); ++r) {
    ASSERT_EQ(fm_sheet_set_text(book.wb.handle, 0U, r + 1U, 0U, rows[r].region), 0);
    ASSERT_EQ(fm_sheet_set_text(book.wb.handle, 0U, r + 1U, 1U, rows[r].kind), 0);
    ASSERT_EQ(fm_sheet_set_number(book.wb.handle, 0U, r + 1U, 2U, rows[r].amount), 0);
  }
  const std::string ref = "A1:C" + std::to_string(rows.size() + 1U);
  ASSERT_EQ(SetPivotCacheWorksheetSource(book.wb.handle, book.cache, 1, ref.c_str(), "Sheet1", nullptr), 0)
      << fm_get_last_error_message();
}

// Sorts Region by the first data field within item `item` of field `by`, as a loaded file states it.
void SortRegionByItem(const Book& book, std::size_t by, std::size_t item, bool ascending = false) {
  formulon::pivot::PivotField& region = book.table().mutable_fields()[kRegionField];
  region.sort = formulon::pivot::SortSpec{};
  region.sort.ascending = ascending;
  region.sort.stated = true;
  region.raw_children_xml =
      "<autoSortScope><pivotArea dataOnly=\"0\" outline=\"0\" fieldPosition=\"0\"><references count=\"2\"><reference "
      "field=\"4294967294\" count=\"1\" selected=\"0\"><x v=\"0\"/></reference><reference field=\"" +
      std::to_string(by) + "\" count=\"1\" selected=\"0\"><x v=\"" + std::to_string(item) +
      "\"/></reference></references></pivotArea></autoSortScope>";
  formulon::pivot::clear_derived_state(book.table());
}

// Region on rows, `by` on columns, both listing their items as the source does, and the sum of `amount`.
void AddReport(Book& book, std::size_t by, std::size_t amount) {
  fm_workbook_t* const wb = book.wb.handle;
  ASSERT_EQ(fm_workbook_add_sheet(wb, "PV", 1U, &book.sheet), 0) << fm_get_last_error_message();
  fm_pivot_spec_t spec{sizeof(fm_pivot_spec_t), "PT", book.cache, 2U, 0U};
  std::size_t pivot = 0;
  ASSERT_EQ(fm_sheet_add_pivot(wb, book.sheet, &spec, &pivot), 0) << fm_get_last_error_message();
  for (const std::size_t field : {kRegionField, by}) {
    fm_pivot_field_patch_t manual = FM_STRUCT_INIT(fm_pivot_field_patch_t);
    manual.sort_order_op = FM_PATCH_OP_SET;
    manual.sort_order = FM_PIVOT_SORT_ORDER_MANUAL;
    ASSERT_EQ(fm_sheet_update_pivot_field(wb, book.sheet, kPivot, field, &manual), 0) << fm_get_last_error_message();
    ASSERT_EQ(fm_sheet_set_pivot_field_axis(wb, book.sheet, kPivot, field,
                                            field == kRegionField ? FM_PIVOT_AXIS_ROW : FM_PIVOT_AXIS_COLUMN),
              0)
        << fm_get_last_error_message();
  }
  fm_pivot_data_field_t data = FM_STRUCT_INIT(fm_pivot_data_field_t);
  data.field_index = static_cast<std::uint32_t>(amount);
  data.aggregation = FM_PIVOT_AGGREGATION_SUM;
  ASSERT_EQ(fm_sheet_add_pivot_data_field(wb, book.sheet, kPivot, &data, ignored_index()), 0)
      << fm_get_last_error_message();
}

// Region by Kind over `rows`, sorted by the amounts of the item at position 1: Q.
void BuildSortedByQ(Book& book, const std::vector<SourceRow>& rows = kRows) {
  ASSERT_EQ(fm_workbook_create_default(&book.wb.handle), 0);
  ASSERT_EQ(fm_workbook_add_pivot_cache(book.wb.handle, 0U, &book.cache), 0) << fm_get_last_error_message();
  ASSERT_NO_FATAL_FAILURE(WriteSource(book, rows, "Kind"));
  ASSERT_EQ(fm_workbook_refresh_pivot_cache(book.wb.handle, book.cache), 0) << fm_get_last_error_message();
  ASSERT_NO_FATAL_FAILURE(AddReport(book, kKindField, 2U));
  SortRegionByItem(book, kKindField, 1U);
}

// The same report sorted by the amounts of R, which give another order than the item list.
void BuildSortedByR(Book& book) {
  ASSERT_NO_FATAL_FAILURE(BuildSortedByQ(book));
  SortRegionByItem(book, kKindField, 2U);
}

Texts Labels(const fm_workbook_t* wb, std::size_t sheet, fm_pivot_cell_kind_t kind) {
  Texts out;
  PivotCellsGuard report;
  EXPECT_EQ(fm_sheet_get_pivot_layout(wb, sheet, kPivot, &report.handle), 0) << fm_get_last_error_message();
  for (const fm_pivot_cell_info_t& cell : CollectCells(report.handle)) {
    if (cell.kind == kind && cell.value.kind == FM_VALUE_KIND_TEXT && cell.value.u.text != nullptr) {
      out.emplace_back(cell.value.u.text);
    }
  }
  return out;
}

// The report's regions in order, whether Region is still sorted, and the same after a save and load in either format.
void ExpectRegions(const Book& book, const Texts& regions, bool sorted) {
  const auto check = [&](const fm_workbook_t* wb) {
    EXPECT_EQ(Labels(wb, book.sheet, FM_PIVOT_CELL_KIND_ROW_LABEL), regions);
    fm_pivot_field_info_t info = FM_STRUCT_INIT(fm_pivot_field_info_t);
    ASSERT_EQ(fm_sheet_get_pivot_field_at(wb, book.sheet, kPivot, kRegionField, &info), 0)
        << fm_get_last_error_message();
    EXPECT_EQ(info.sort_order, sorted ? FM_PIVOT_SORT_ORDER_DESCENDING : FM_PIVOT_SORT_ORDER_MANUAL);
  };
  check(book.wb.handle);
  EXPECT_EQ(book.table().fields()[kRegionField].raw_children_xml.empty(), !sorted);
  for (const fm_workbook_format_t format : {FM_WORKBOOK_FORMAT_XLSX, FM_WORKBOOK_FORMAT_XLSB}) {
    SCOPED_TRACE(format == FM_WORKBOOK_FORMAT_XLSX ? "xlsx" : "xlsb");
    BufferGuard saved;
    ASSERT_EQ(fm_workbook_save(book.wb.handle, format, &saved.data, &saved.len), 0) << fm_get_last_error_message();
    WorkbookGuard loaded;
    ASSERT_EQ(fm_workbook_load(saved.data, saved.len, nullptr, &loaded.handle), 0) << fm_get_last_error_message();
    check(loaded.handle);
  }
}

Texts Kinds(const Book& book) {
  return Labels(book.wb.handle, book.sheet, FM_PIVOT_CELL_KIND_COLUMN_LABEL);
}

void Refresh(const Book& book, const std::vector<SourceRow>& rows, const char* kind_header) {
  ASSERT_NO_FATAL_FAILURE(WriteSource(book, rows, kind_header));
  ASSERT_EQ(fm_workbook_refresh_pivot_cache(book.wb.handle, book.cache), 0) << fm_get_last_error_message();
}

void RetainNoMissingItems(const Book& book) {
  for (const std::unique_ptr<formulon::pivot::PivotCache>& cache : book.wb.handle->workbook().mutable_pivot_caches()) {
    cache->set_missing_items_limit(0U);
  }
}

const Texts kByQ = {"North", "South", "East"};
const Texts kByR = {"East", "South", "North"};
// The order Region's items are listed in, which a manual order shows.
const Texts kListed = {"North", "South", "East"};

TEST(PivotItemSort, AFieldIsOrderedByTheValuesOfOneColumn) {
  Book book;
  ASSERT_NO_FATAL_FAILURE(BuildSortedByQ(book));
  ExpectRegions(book, kByQ, true);
  SortRegionByItem(book, kKindField, 2U);
  ExpectRegions(book, kByR, true);
}

// Region listing its items as `listed`, sorted by Q, where East and Lake have no row; returns the regions shown.
Texts RegionsByQ(const Texts& listed, bool ascending) {
  std::vector<SourceRow> rows;
  for (const std::string& region : listed) {
    rows.push_back({region.c_str(), "P", 1.0 + static_cast<double>(rows.size())});
  }
  const SourceRow by_q[] = {{"North", "Q", 10}, {"South", "Q", 20}, {"West", "Q", 0}, {"Central", "Q", -5}};
  rows.insert(rows.end(), std::begin(by_q), std::end(by_q));
  if (std::find(listed.begin(), listed.end(), "Port") != listed.end()) {
    rows.push_back({"Port", "Q", 0});
  }
  Book book;
  BuildSortedByQ(book, rows);
  if (testing::Test::HasFatalFailure()) {
    return {};
  }
  SortRegionByItem(book, kKindField, 1U, ascending);
  return Labels(book.wb.handle, book.sheet, FM_PIVOT_CELL_KIND_ROW_LABEL);
}

// A region without a row counts as zero: it stands with the regions at zero, between the positive and the negative
// amounts, in both directions.
TEST(PivotItemSort, ARowWithoutAValueInTheColumnCountsAsZero) {
  const std::vector<Texts> lists = {{"North", "South", "West", "East", "Central"},
                                    {"North", "South", "East", "West", "Central"},
                                    {"North", "South", "East", "West", "Central", "Port", "Lake"}};
  for (const Texts& listed : lists) {
    for (const bool ascending : {false, true}) {
      SCOPED_TRACE(std::to_string(listed.size()) + (ascending ? " ascending" : " descending"));
      Texts regions = RegionsByQ(listed, ascending);
      ASSERT_EQ(regions.size(), listed.size());
      const std::ptrdiff_t first = ascending ? 1 : 2;
      const std::ptrdiff_t zeros = static_cast<std::ptrdiff_t>(listed.size()) - 3;
      std::sort(regions.begin() + first, regions.begin() + first + zeros);
      Texts expected = ascending ? Texts{"Central"} : Texts{"South", "North"};
      const Texts at_zero = zeros == 2 ? Texts{"East", "West"} : Texts{"East", "Lake", "Port", "West"};
      expected.insert(expected.end(), at_zero.begin(), at_zero.end());
      const Texts last = ascending ? Texts{"North", "South"} : Texts{"Central"};
      expected.insert(expected.end(), last.begin(), last.end());
      EXPECT_EQ(regions, expected);
    }
  }
}

// The same reports in the order Excel saves, equal amounts included.
TEST(PivotItemSort, EqualAmountsTakeExcelsOrder) {
  const Texts zero_first = {"North", "South", "West", "East", "Central"};
  EXPECT_EQ(RegionsByQ(zero_first, false), (Texts{"South", "North", "East", "West", "Central"}));
  EXPECT_EQ(RegionsByQ(zero_first, true), (Texts{"Central", "West", "East", "North", "South"}));
  const Texts empty_first = {"North", "South", "East", "West", "Central"};
  EXPECT_EQ(RegionsByQ(empty_first, false), (Texts{"South", "North", "West", "East", "Central"}));
  EXPECT_EQ(RegionsByQ(empty_first, true), (Texts{"Central", "East", "West", "North", "South"}));
  const Texts seven = {"North", "South", "East", "West", "Central", "Port", "Lake"};
  EXPECT_EQ(RegionsByQ(seven, false), (Texts{"South", "North", "Port", "Lake", "East", "West", "Central"}));
  EXPECT_EQ(RegionsByQ(seven, true), (Texts{"Central", "West", "Lake", "Port", "East", "North", "South"}));
}

TEST(PivotItemSort, ANewItemLeavesTheSortOnItsColumn) {
  Book book;
  ASSERT_NO_FATAL_FAILURE(BuildSortedByQ(book));
  std::vector<SourceRow> rows = kRows;
  rows.push_back({"South", "A", 5});
  ASSERT_NO_FATAL_FAILURE(Refresh(book, rows, "Kind"));
  EXPECT_EQ(Kinds(book), (Texts{"P", "Q", "R", "A"}));
  ExpectRegions(book, kByQ, true);
}

TEST(PivotItemSort, ALostItemKeptAsMissingLeavesTheSortOnItsColumn) {
  Book book;
  ASSERT_NO_FATAL_FAILURE(BuildSortedByQ(book));
  ASSERT_NO_FATAL_FAILURE(Refresh(book, RowsWithout("P"), "Kind"));
  EXPECT_EQ(Kinds(book), (Texts{"Q", "R"}));
  ExpectRegions(book, kByQ, true);
}

// The item list closes up, and the item now at the position the sort names is R.
TEST(PivotItemSort, WithoutMissingItemsTheSortPassesToTheNextItem) {
  for (const char* const lost : {"P", "Q"}) {
    SCOPED_TRACE(lost);
    Book book;
    ASSERT_NO_FATAL_FAILURE(BuildSortedByQ(book));
    RetainNoMissingItems(book);
    ASSERT_NO_FATAL_FAILURE(Refresh(book, RowsWithout(lost), "Kind"));
    ExpectRegions(book, kByR, true);
  }
}

// A sort that ended leaves the order of the item list, not the one last shown, and a further refresh keeps it.
TEST(PivotItemSort, TheSortEndsWhenItsItemIsKeptAsMissing) {
  Book book;
  ASSERT_NO_FATAL_FAILURE(BuildSortedByR(book));
  ExpectRegions(book, kByR, true);
  for (int refresh = 0; refresh < 2; ++refresh) {
    ASSERT_NO_FATAL_FAILURE(Refresh(book, RowsWithout("R"), "Kind"));
    EXPECT_EQ(Kinds(book), (Texts{"P", "Q"}));
    ExpectRegions(book, kListed, false);
  }
}

TEST(PivotItemSort, TheSortEndsWhenTheColumnFieldLeavesTheReport) {
  for (const bool by_order : {false, true}) {
    SCOPED_TRACE(by_order ? "column field order" : "field axis");
    Book book;
    ASSERT_NO_FATAL_FAILURE(BuildSortedByR(book));
    if (by_order) {
      ASSERT_EQ(fm_sheet_set_pivot_column_field_order(book.wb.handle, book.sheet, kPivot, nullptr, 0U), 0)
          << fm_get_last_error_message();
    } else {
      ASSERT_EQ(fm_sheet_set_pivot_field_axis(book.wb.handle, book.sheet, kPivot, kKindField, FM_PIVOT_AXIS_ABSENT), 0)
          << fm_get_last_error_message();
    }
    ExpectRegions(book, kListed, false);
    ASSERT_EQ(fm_sheet_set_pivot_field_axis(book.wb.handle, book.sheet, kPivot, kKindField, FM_PIVOT_AXIS_COLUMN), 0)
        << fm_get_last_error_message();
    EXPECT_EQ(Kinds(book), (Texts{"P", "Q", "R"}));
    ExpectRegions(book, kListed, false);
  }
}

TEST(PivotItemSort, TheSortEndsWhenTheColumnFieldMovesToAnotherAxis) {
  const std::uint32_t kind = static_cast<std::uint32_t>(kKindField);
  const std::uint32_t rows[] = {static_cast<std::uint32_t>(kRegionField), kind};
  for (const bool page : {true, false}) {
    for (const bool by_order : {false, true}) {
      SCOPED_TRACE(std::string(page ? "page" : "row") + (by_order ? " field order" : " field axis"));
      Book book;
      ASSERT_NO_FATAL_FAILURE(BuildSortedByR(book));
      fm_workbook_t* const wb = book.wb.handle;
      if (!by_order) {
        ASSERT_EQ(fm_sheet_set_pivot_field_axis(wb, book.sheet, kPivot, kKindField,
                                                page ? FM_PIVOT_AXIS_PAGE : FM_PIVOT_AXIS_ROW),
                  0)
            << fm_get_last_error_message();
      } else if (page) {
        ASSERT_EQ(fm_sheet_set_pivot_page_field_order(wb, book.sheet, kPivot, &kind, 1U), 0)
            << fm_get_last_error_message();
      } else {
        ASSERT_EQ(fm_sheet_set_pivot_row_field_order(wb, book.sheet, kPivot, rows, 2U), 0)
            << fm_get_last_error_message();
      }
      EXPECT_TRUE(book.table().fields()[kRegionField].sort.manual);
      if (page) {
        ExpectRegions(book, kListed, false);
      }
      ASSERT_EQ(fm_sheet_set_pivot_field_axis(wb, book.sheet, kPivot, kKindField, FM_PIVOT_AXIS_COLUMN), 0)
          << fm_get_last_error_message();
      EXPECT_EQ(Kinds(book), (Texts{"P", "Q", "R"}));
      ExpectRegions(book, kListed, false);
    }
  }
}

// Naming the column field again for the axis it is on moves nothing.
TEST(PivotItemSort, TheSortStaysWhenTheColumnFieldKeepsItsAxis) {
  Book book;
  ASSERT_NO_FATAL_FAILURE(BuildSortedByR(book));
  const std::uint32_t kind = static_cast<std::uint32_t>(kKindField);
  ASSERT_EQ(fm_sheet_set_pivot_field_axis(book.wb.handle, book.sheet, kPivot, kKindField, FM_PIVOT_AXIS_COLUMN), 0)
      << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_set_pivot_column_field_order(book.wb.handle, book.sheet, kPivot, &kind, 1U), 0)
      << fm_get_last_error_message();
  ExpectRegions(book, kByR, true);
}

TEST(PivotItemSort, TheSortEndsWhenARefreshLosesTheColumnField) {
  Book book;
  ASSERT_NO_FATAL_FAILURE(BuildSortedByR(book));
  ASSERT_NO_FATAL_FAILURE(Refresh(book, kRows, "Type"));
  EXPECT_EQ(Kinds(book), Texts{});
  ExpectRegions(book, kListed, false);
}

// The dates of the three kinds, grouped by month while the sort names one of them, then ungrouped while it names a
// month.
TEST(PivotItemSort, TheSortEndsWhenItsDatesAreGroupedOrUngrouped) {
  Book book;
  ASSERT_EQ(fm_workbook_create_default(&book.wb.handle), 0);
  fm_workbook_t* const wb = book.wb.handle;
  ASSERT_EQ(fm_workbook_add_pivot_cache(wb, 0U, &book.cache), 0) << fm_get_last_error_message();
  ASSERT_NO_FATAL_FAILURE(WriteSource(book, kRows, "Date"));
  const double days[] = {45296.0, 45328.0, 45358.0};  // 2024-01-05, 2024-02-06, 2024-03-07.
  std::vector<fm_cell_entry_t> dates(kRows.size());
  for (std::size_t i = 0; i < dates.size(); ++i) {
    dates[i].value.kind = FM_VALUE_KIND_NUMBER;
    dates[i].value.u.number = days[i / 3U];
    dates[i].date_format = FM_CELL_DATE_FORMAT_DATE;
  }
  const fm_cell_rect_t date_cells{1U, 1U, 9U, 1U};
  ASSERT_EQ(fm_sheet_set_cell_block(wb, 0U, &date_cells, dates.data(), dates.size()), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_workbook_refresh_pivot_cache(wb, book.cache), 0) << fm_get_last_error_message();
  ASSERT_NO_FATAL_FAILURE(AddReport(book, 1U, 2U));
  SortRegionByItem(book, 1U, 2U);
  EXPECT_EQ(Labels(wb, book.sheet, FM_PIVOT_CELL_KIND_ROW_LABEL), kByR);
  constexpr double kAuto = std::numeric_limits<double>::quiet_NaN();
  ASSERT_EQ(SetPivotFieldDateGroup(wb, book.sheet, kPivot, 1U, FM_PIVOT_PERIOD_MONTHS, FM_PIVOT_CALENDAR_GREGORIAN, 1U,
                                   kAuto, kAuto),
            0)
      << fm_get_last_error_message();
  ASSERT_EQ(Kinds(book).size(), 3U);
  ExpectRegions(book, kListed, false);
  // The item at position 0 stands for the dates before the first month.
  ASSERT_EQ(book.table().col_field_order().size(), 1U);
  SortRegionByItem(book, book.table().col_field_order()[0], 2U);
  EXPECT_EQ(Labels(wb, book.sheet, FM_PIVOT_CELL_KIND_ROW_LABEL), kByQ);
  SortRegionByItem(book, book.table().col_field_order()[0], 3U);
  EXPECT_EQ(Labels(wb, book.sheet, FM_PIVOT_CELL_KIND_ROW_LABEL), kByR);

  ASSERT_EQ(fm_sheet_set_pivot_field_date_group(wb, book.sheet, kPivot, 1U, nullptr), 0) << fm_get_last_error_message();
  ExpectRegions(book, kListed, false);
}

// A source column put in front moves the column field to another index; the sort stays with it.
TEST(PivotItemSort, TheSortFollowsItsColumnFieldToANewIndex) {
  Book book;
  ASSERT_NO_FATAL_FAILURE(BuildSortedByR(book));
  fm_workbook_t* const wb = book.wb.handle;
  ASSERT_EQ(fm_sheet_insert_columns(wb, 0U, 1U, 1U), 0) << fm_get_last_error_message();
  ASSERT_EQ(fm_sheet_set_text(wb, 0U, 0U, 1U, "Note"), 0);
  ASSERT_EQ(SetPivotCacheWorksheetSource(wb, book.cache, 1, "A1:D10", "Sheet1", nullptr), 0);
  ASSERT_EQ(fm_workbook_refresh_pivot_cache(wb, book.cache), 0) << fm_get_last_error_message();
  EXPECT_EQ(Kinds(book), (Texts{"P", "Q", "R"}));
  ExpectRegions(book, kByR, true);
}

}  // namespace
