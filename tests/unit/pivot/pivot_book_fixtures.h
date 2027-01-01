//
// Shared fixtures for tests of a pivot inside a workbook: the cache over a Region / Product / Amt source
// on the first sheet, and the pivots of the second.

#ifndef FORMULON_TESTS_UNIT_PIVOT_PIVOT_BOOK_FIXTURES_H_
#define FORMULON_TESTS_UNIT_PIVOT_PIVOT_BOOK_FIXTURES_H_

#include <cstddef>
#include <cstdint>
#include <string>
#include <utility>

#include "pivot/pivot_cache.h"
#include "pivot/pivot_table.h"
#include "pivot/pivot_types.h"
#include "sheet.h"
#include "value.h"
#include "workbook.h"

namespace formulon::pivot::book_test {

inline constexpr std::size_t kDataSheet = 0U;
inline constexpr std::size_t kPivotSheet = 1U;
inline constexpr std::uint32_t kCacheId = 1U;

inline PivotField Field(std::string name, PivotAxis axis = PivotAxis::None) {
  PivotField field;
  field.source_name = std::move(name);
  field.axis = axis;
  return field;
}

// The cache the base source reads to: Region and Product shared, Amt inline.
inline PivotCache BaseCache(const std::string& sheet_name) {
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
  WorksheetSource& source = cache.mutable_worksheet_source();
  source.present = true;
  source.ref = "A1:C6";
  source.sheet = sheet_name;
  return cache;
}

inline PivotTable& PivotAt(Workbook& wb, std::size_t index = 0U) {
  return *wb.sheet(kPivotSheet).mutable_pivot_tables()[index];
}

}  // namespace formulon::pivot::book_test

#endif  // FORMULON_TESTS_UNIT_PIVOT_PIVOT_BOOK_FIXTURES_H_
