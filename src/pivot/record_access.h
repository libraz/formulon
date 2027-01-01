//
// Cache-record value extraction. Pulled out so the filter engine, the
// hierarchy builder, and the aggregator can all index a record's field
// through the same code path.

#ifndef FORMULON_PIVOT_RECORD_ACCESS_H_
#define FORMULON_PIVOT_RECORD_ACCESS_H_

#include <algorithm>
#include <cmath>
#include <cstddef>
#include <optional>
#include <utility>
#include <vector>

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

/// Fixes every cell encoding `record` leaves to inference, so a field turning
/// shared does not reread another field's numbers as indices.
inline void pin_cell_encodings(const PivotCache& cache, PivotCacheRecord& record) {
  if (record.cell_is_index.size() >= record.cells.size()) {
    return;
  }
  std::vector<bool> pinned(record.cells.size(), false);
  for (std::size_t fi = 0; fi < pinned.size() && fi < cache.fields().size(); ++fi) {
    pinned[fi] = cell_is_shared_index(record, cache.fields()[fi], fi);
  }
  record.cell_is_index = std::move(pinned);
}

/// The spelling `field_index`'s `<x v>` was read with, while the cell still holds what it read as (the index, or
/// Blank for an unreadable one); nullptr for the canonical decimal or a cell edited since.
inline const PivotIndexText* live_index_text(const PivotCacheRecord& record, std::size_t field_index) {
  if (field_index >= record.cells.size() || field_index >= record.cell_is_index.size() ||
      !record.cell_is_index[field_index]) {
    return nullptr;
  }
  const Value& cell = record.cells[field_index];
  for (const PivotIndexText& entry : record.index_texts) {
    if (entry.field != field_index) {
      continue;
    }
    const bool holds = entry.index.has_value()
                           ? cell.is_number() && cell.as_number() == static_cast<double>(*entry.index)
                           : cell.is_blank();
    return holds ? &entry : nullptr;
  }
  return nullptr;
}

/// True when the record holds an `<x v>` that does not read as an index.
inline bool record_has_unreadable_index(const PivotCacheRecord& record) {
  for (const PivotIndexText& entry : record.index_texts) {
    if (!entry.index.has_value() && live_index_text(record, entry.field) == &entry) {
      return true;
    }
  }
  return false;
}

/// True when some record indexes a shared item its field does not have (an integral index past `shared_items`).
inline bool cache_has_dangling_index(const PivotCache& cache) {
  const std::vector<PivotCacheField>& fields = cache.fields();
  for (const PivotCacheRecord& record : cache.records()) {
    const std::size_t count = std::min(fields.size(), record.cells.size());
    for (std::size_t i = 0; i < count; ++i) {
      const Value& cell = record.cells[i];
      if (cell.is_number() && cell_is_shared_index(record, fields[i], i) &&
          cell.as_number() >= static_cast<double>(fields[i].shared_items.size()) &&
          cell.as_number() == std::floor(cell.as_number())) {
        return true;
      }
    }
  }
  return false;
}

/// The refusal message of a re-layout, cache edit, new report or Show Details on a cache Excel keeps as drawn.
inline constexpr const char* kRelayoutRefusal = "the pivot cache records cannot be laid out until a refresh";

/// True when Excel keeps every report on `cache` as drawn and refuses any re-layout, new report or Show Details
/// until a refresh rebuilds the records: its saved records are invalid, a record index does not read, or one
/// indexes a shared item its field does not have.
inline bool cache_refuses_relayout(const PivotCache& cache) {
  return cache.records_invalid() || cache_has_dangling_index(cache) ||
         std::any_of(cache.records().begin(), cache.records().end(), record_has_unreadable_index);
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
  const std::optional<std::size_t> index = shared_item_index(cache, record, field_index);
  if (!index.has_value()) {
    return Value::blank();
  }
  const std::vector<Value>& pictures = cache.fields()[field_index].shared_item_picture;
  return *index < pictures.size() ? pictures[*index] : Value::blank();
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
