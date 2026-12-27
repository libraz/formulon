//
// "Show values as" transforms applied after the raw aggregation has
// finished. Every cell of the report for a data field with
// `show_as != Normal` -- leaves, subtotals, margin totals and the grand
// total -- is recomputed from a snapshot of the untransformed grid, so a
// transformed cell never feeds another cell's reference.
//
// Cells are addressed by item path on each axis. Modes along a base field
// (difference, percent, running total, rank, percent of parent) act on the
// siblings of the cell at the base field's depth; the cells at or above
// that depth (the totals along the base field) render blank.
//
// After mutation, the legacy mirror `result.subtotals[i]` is re-synced
// from `result.row_subtotals[i].values`, and `result.grand_total` is
// re-synced from `result.grand_totals[0]`.

#ifndef FORMULON_PIVOT_SHOW_VALUES_AS_H_
#define FORMULON_PIVOT_SHOW_VALUES_AS_H_

#include <cstddef>
#include <cstdint>
#include <optional>
#include <vector>

#include "pivot/pivot_cache.h"
#include "pivot/pivot_result.h"
#include "pivot/pivot_table.h"

namespace formulon::pivot {

/// Applies the `show_as` transform of every data field in `table` to
/// `result`. `cache` is the table's bound cache, which labels a specific
/// `baseItem`.
void apply_show_values_as_transforms(const PivotTable& table, const PivotCache& cache, PivotResult& result);

/// Leaf lines on each axis of an evaluated report.
struct PivotLeafCounts {
  std::size_t rows = 0;
  std::size_t cols = 0;
};

/// A data field's base field and item as a file states them.
struct ShowAsBase {
  std::uint32_t field = 0;
  std::uint32_t item = 0;
};

/// True for the modes that read a base field: running totals, differences, percent of, rank and
/// percent of parent.
bool is_base_mode(ShowValuesAs mode);

/// True for the modes that read a base item: difference, percent difference and percent of.
bool reads_base_item(ShowValuesAs mode);

/// The base field and item the transform of `df` reads, for a report with `leaves` leaf lines: the
/// set ones, else the field the transform falls back to and, for the modes that read an item
/// (difference, percent difference, percent of), "(previous)". An unread item and a mode that reads
/// no base state the set values or 0. Nullopt when a base-reading mode has no base field set and
/// none to fall back to, including a lone axis whose leaf counts are unknown.
std::optional<ShowAsBase> show_as_base(const PivotTable& table, const PivotDataField& df,
                                       std::optional<PivotLeafCounts> leaves);

}  // namespace formulon::pivot

#endif  // FORMULON_PIVOT_SHOW_VALUES_AS_H_
