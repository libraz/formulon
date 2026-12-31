//
// Value-axis filter pass (top / bottom N, percent and sum, value
// comparisons) of the pivot evaluator, run after grand totals are emitted.
//

#ifndef FORMULON_PIVOT_VALUE_FILTER_PASS_H_
#define FORMULON_PIVOT_VALUE_FILTER_PASS_H_

#include <cstddef>
#include <optional>
#include <utility>
#include <vector>

#include "pivot/aggregator.h"
#include "pivot/calculated.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_result.h"
#include "pivot/pivot_table.h"
#include "pivot/pivot_types.h"
#include "value.h"

namespace formulon::pivot {

/// The value data-field `slot` of `table` shows for one group of a pivot axis. Each plain slot is
/// `plain_slot(j)`; a calculated field then evaluates its formula over the hidden Sum slots. A plain
/// `slot` reads only its own. Text results live in `result`.
template <typename PlainSlot>
Value group_slot_value(const PivotTable& table, const CalculatedPlan& plan, std::size_t slot, PivotResult& result,
                       PlainSlot&& plain_slot) {
  const std::vector<bool>& calculated = plan.calculated_slots();
  if (slot >= calculated.size() || !calculated[slot]) {
    return plain_slot(slot);
  }
  std::vector<Value> slots(table.data_fields().size(), Value::blank());
  for (std::size_t j = 0; j < slots.size(); ++j) {
    if (j >= calculated.size() || !calculated[j]) {
      slots[j] = plain_slot(j);
    }
  }
  plan.fill_field_slots(slots, result);
  return slots[slot];
}

/// Total fills shared by the evaluator and the value-filter pass, re-aggregated from `buckets`. Leaf lists are in
/// `buckets` coordinates; each fill writes only the slots its output already holds.

/// `result.row_leaf_totals[r]` over `row_leaves[r]` x `col_leaves`, and `result.col_leaf_totals[c]` over
/// `row_leaves` x `col_leaves[c]`.
void fill_leaf_totals(const PivotTable& table, const PivotCache& cache, const RecordBuckets& buckets,
                      const std::vector<std::size_t>& row_leaves, const std::vector<std::size_t>& col_leaves,
                      PivotResult& result);

/// `subtotal.values` over `rows` x `col_leaves` (`records` is their chained view) and `subtotal.col_values[c]` over
/// `rows` x `col_leaves[c]` (`col_records.views[c]`), with the subtotal's own function per data field.
void fill_row_subtotal(const PivotTable& table, const PivotCache& cache, const RecordBuckets& buckets, bool both_axes,
                       const std::vector<std::size_t>& rows, const std::vector<std::size_t>& col_leaves,
                       const RecordIndexView& records, const LeafRecordViews& col_records, RowSubtotal& subtotal,
                       PivotResult& result);

/// `subtotal.values[r]` over `row_leaves[r]` x `cols` (`row_records.views[r]`) and `subtotal.total` over
/// `row_leaves` x `cols` (`records` is their chained view).
void fill_col_subtotal(const PivotTable& table, const PivotCache& cache, const RecordBuckets& buckets, bool both_axes,
                       const std::vector<std::size_t>& row_leaves, const std::vector<std::size_t>& cols,
                       const RecordIndexView& records, const LeafRecordViews& row_records, ColSubtotal& subtotal,
                       PivotResult& result);

/// `out[df]`, the row subtotal over `rows` crossed with `col_subtotal` over `cols`, with the column subtotal's
/// function.
void fill_subtotal_intersection(const PivotTable& table, const PivotCache& cache, const RecordBuckets& buckets,
                                const std::vector<std::size_t>& rows, const std::vector<std::size_t>& cols,
                                const ColSubtotal& col_subtotal, std::vector<Value>& out, PivotResult& result);

/// `result.grand_totals` over `row_leaves` x `col_leaves`, then the single-value mirror.
void fill_grand_totals(const PivotTable& table, const PivotCache& cache, const RecordBuckets& buckets, bool both_axes,
                       const std::vector<std::size_t>& row_leaves, const std::vector<std::size_t>& col_leaves,
                       PivotResult& result);

/// The axis and depth a value filter on field `field_index` prunes: the field's own place on the row or column axis,
/// wherever the field was when the filter was added. On a field on neither, a value filter is kept and prunes nothing.
std::optional<std::pair<PivotAxis, std::size_t>> value_filter_target(const PivotTable& table, std::size_t field_index);

/// Applies every value-axis filter of `table` to `result`.
///
/// A filter on the field at axis depth d keeps or drops whole depth-d items,
/// scored by the item's own aggregate over the records still standing and
/// ranked within each depth-(d-1) parent independently, as Excel does. The
/// row/col tree is then collapsed by dropping unkept leaves and any interior
/// node whose subtree becomes empty; a subtotal whose group is filtered away
/// entirely is dropped along with the leaves it covered.
///
/// Every total -- grand totals, per-leaf totals, and surviving subtotal
/// values -- is then recomputed from `buckets` restricted to the surviving
/// leaves: Excel's Top-N grand total covers only the visible rows, not the
/// pre-filter set (verified against pivot_value_date_filters.xlsx /
/// pivot_recurring_period_filter.xlsx).
///
/// The value types of `active_filters()` run in document order, each pruning
/// what the previous ones left. An item scores the value its row or column
/// shows: with calculated cells (`has_calculated_cells`) or on a calculated
/// field that is the fold of its cells, the field's formula applied last;
/// otherwise its aggregate over its records. An item with no records that
/// shows nothing scores 0. The subtotal leaf sets are recompacted in step
/// with the pruned leaves.
///
/// A filter that keeps only items without records leaves every total as it
/// was. Returns true when the totals were re-derived.
///
/// The leaf counts are passed explicitly because either may be 0 (an axis
/// field with no surviving records), leaving `buckets` empty.
bool apply_value_filters(const PivotTable& table, const PivotCache& cache, const RecordBuckets& buckets,
                         std::size_t row_leaf_count, std::size_t col_leaf_count, PivotResult& result,
                         std::vector<std::vector<std::size_t>>& row_subtotal_leaf_sets,
                         std::vector<std::vector<std::size_t>>& col_subtotal_leaf_sets, const CalculatedPlan& plan,
                         bool has_calculated_cells);

}  // namespace formulon::pivot

#endif  // FORMULON_PIVOT_VALUE_FILTER_PASS_H_
