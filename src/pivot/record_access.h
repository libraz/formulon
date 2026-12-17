//
// Cache-record value extraction. Pulled out so the filter engine, the
// hierarchy builder, and the aggregator can all index a record's field
// through the same code path.

#ifndef FORMULON_PIVOT_RECORD_ACCESS_H_
#define FORMULON_PIVOT_RECORD_ACCESS_H_

#include <cstddef>
#include <optional>

#include "pivot/pivot_cache.h"
#include "utils/checked_index.h"
#include "value.h"

namespace formulon::pivot {

/// True when cell `i` of `record` holds an index into `field.shared_items`.
/// The captured per-cell flag decides when present; otherwise a numeric cell of
/// a shared field is an index unless it is marked a date.
inline bool cell_is_shared_index(const PivotCacheRecord& record, const PivotCacheField& field, std::size_t i) {
  if (i < record.cell_is_index.size()) {
    return record.cell_is_index[i];
  }
  return i < record.cells.size() && !field.shared_items.empty() && record.cells[i].is_number() &&
         !(i < record.cell_is_date.size() && record.cell_is_date[i]);
}

/// The `shared_items` position `(record, field_index)` resolves to, or nullopt when the cell is inline or out
/// of range. Equal positions always yield the same `cell_value`.
inline std::optional<std::size_t> shared_item_index(const PivotCache& cache, const PivotCacheRecord& record,
                                                    std::size_t field_index) {
  if (field_index >= cache.fields().size() || field_index >= record.cells.size()) {
    return std::nullopt;
  }
  const auto& field = cache.fields()[field_index];
  const Value& cell = record.cells[field_index];
  if (!cell.is_number() || !cell_is_shared_index(record, field, field_index)) {
    return std::nullopt;
  }
  // A hand-built cache carries whatever number the embedder stored, so the
  // index is validated against `shared_items` before it is narrowed.
  return index_from_double(cell.as_number(), field.shared_items.size());
}

/// Pulls the effective `Value` for `(record, field)`. When the field is
/// shared (`shared_items` non-empty), the record stores a `Number` index
/// into `shared_items`; otherwise the record stores the value inline.
/// Out-of-range record/field/index references collapse to `Blank` so the
/// rest of the evaluator can stay branch-free; cache-record corruption
/// is the OOXML reader's responsibility to surface.
inline Value cell_value(const PivotCache& cache, const PivotCacheRecord& record, std::size_t field_index) {
  if (field_index >= cache.fields().size() || field_index >= record.cells.size()) {
    return Value::blank();
  }
  const auto& field = cache.fields()[field_index];
  const Value& cell = record.cells[field_index];
  // An inline cell is returned verbatim even inside a shared field, as is an
  // index flag on a non-numeric cell; an index cell resolves against
  // `shared_items`, and an invalid index collapses to Blank.
  if (!cell.is_number() || !cell_is_shared_index(record, field, field_index)) {
    return cell;
  }
  const std::optional<std::size_t> index = index_from_double(cell.as_number(), field.shared_items.size());
  return index.has_value() ? field.shared_items[*index] : Value::blank();
}

/// The source picture behind `(record, field_index)` when its shared item is a picture item, else blank.
inline Value cell_picture(const PivotCache& cache, const PivotCacheRecord& record, std::size_t field_index) {
  if (field_index >= cache.fields().size() || field_index >= record.cells.size()) {
    return Value::blank();
  }
  const auto& field = cache.fields()[field_index];
  const Value& cell = record.cells[field_index];
  if (field.shared_item_picture.empty() || !cell.is_number() || !cell_is_shared_index(record, field, field_index)) {
    return Value::blank();
  }
  const std::optional<std::size_t> index = index_from_double(cell.as_number(), field.shared_items.size());
  return index.has_value() && *index < field.shared_item_picture.size() ? field.shared_item_picture[*index]
                                                                        : Value::blank();
}

/// True when `(record, field_index)` holds a number its source spelled as a date: the shared item's
/// mark for an index cell, the cell's own mark otherwise.
inline bool cell_is_date_value(const PivotCache& cache, const PivotCacheRecord& record, std::size_t field_index) {
  if (field_index >= cache.fields().size() || field_index >= record.cells.size()) {
    return false;
  }
  const auto& field = cache.fields()[field_index];
  if (cell_is_shared_index(record, field, field_index)) {
    const Value& cell = record.cells[field_index];
    const std::optional<std::size_t> index =
        cell.is_number() ? index_from_double(cell.as_number(), field.shared_items.size()) : std::nullopt;
    return index.has_value() && *index < field.shared_item_is_date.size() && field.shared_item_is_date[*index];
  }
  return field_index < record.cell_is_date.size() && record.cell_is_date[field_index];
}

/// True when every present (non-blank) value of `field_index` is a date-marked number, which is what
/// makes a field date-typed. A field holding no value is not contradicted.
inline bool field_holds_only_dates(const PivotCache& cache, std::size_t field_index) {
  for (const PivotCacheRecord& record : cache.records()) {
    if (!cell_value(cache, record, field_index).is_blank() && !cell_is_date_value(cache, record, field_index)) {
      return false;
    }
  }
  return true;
}

}  // namespace formulon::pivot

#endif  // FORMULON_PIVOT_RECORD_ACCESS_H_
