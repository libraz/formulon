//
// Output shape of a single pivot evaluation. Stored on the owning
// `PivotTable` so that `GETPIVOTDATA` can consult the most recent result
// without re-running the aggregation pipeline.

#ifndef FORMULON_PIVOT_PIVOT_RESULT_H_
#define FORMULON_PIVOT_PIVOT_RESULT_H_

#include <deque>
#include <optional>
#include <string>
#include <vector>

#include "pivot/pivot_types.h"
#include "value.h"

namespace formulon::pivot {

/// Tree node for one axis hierarchy. Children of a node represent the next
/// field nested under this label on the same axis: left-to-right on the row
/// axis, top-to-bottom on the column axis. Leaves correspond to rows (row
/// axis) or columns (column axis) in the `values` matrix. Both axes share
/// the one type so every tree walk is linked once, not once per axis.
struct AxisHierarchyNode {
  std::string label;
  std::vector<AxisHierarchyNode> children;
  /// Typed key for this rendered item. A group field's node holds its group
  /// item number. Other nodes retain their Value kind so GETPIVOTDATA can
  /// distinguish, for example, number 1 from text "1" before falling back to
  /// a display-label match.
  std::optional<Value> identity = std::nullopt;
  /// The source picture this node's item stands for, when the item is a picture.
  std::optional<Value> picture = std::nullopt;
  /// True when `identity` is a group item number: an internal key that
  /// matches records and items but that a lookup by value must not address.
  bool identity_is_group_item = false;
  /// True when `identity` is a number the cache holds as a date, which is a
  /// different item from the same number held as a number.
  bool identity_is_date = false;
  /// The `show_detail` of the field item this node renders, when the
  /// field's collapse state is in play and lists that item.
  std::optional<bool> show_detail = std::nullopt;
  /// Number-format code the label was rendered with, for the label cell;
  /// empty when the label is not a formatted number.
  std::string number_format{};
};

/// One row-axis subtotal emitted after all descendant leaves for `labels`.
/// `labels` is the row-field path from the root to the subtotal owner
/// (for example `{"North"}` for a Region-level subtotal).
struct RowSubtotal {
  std::vector<std::string> labels;
  std::uint32_t depth = 0;
  /// A custom subtotal aggregation, or empty to use each data field's aggregation.
  std::optional<Aggregation> aggregation;
  std::vector<Value> values;
  /// Per-column-leaf subtotal values. `col_values[col_leaf][data_field]`
  /// lets layout render a subtotal row across a populated column axis.
  std::vector<std::vector<Value>> col_values;
  /// Per-column-subtotal subtotal values. `col_subtotal_values[col_subtotal][data_field]`
  /// lets layout render the intersection of a subtotal row and subtotal column.
  std::vector<std::vector<Value>> col_subtotal_values;
};

/// One column-axis subtotal emitted after all descendant leaves for
/// `labels`. `values[row_leaf][data_field]` is the subtotal value at that
/// rendered subtotal column.
struct ColSubtotal {
  std::vector<std::string> labels;
  std::uint32_t depth = 0;
  /// A custom subtotal aggregation shared by every data field, or empty
  /// when each data field uses its own configured aggregation.
  std::optional<Aggregation> aggregation;
  std::vector<std::vector<Value>> values;
  /// The subtotal's own total across every row leaf, re-aggregated from
  /// the underlying records rather than summed from `values`.
  /// `total[data_field]`. Mirrors `RowSubtotal::values`, which is the
  /// same quantity for a row subtotal; used as the PercentOfCol
  /// denominator for this subtotal column.
  std::vector<Value> total;
};

/// One page-axis (report filter) field as it is drawn above the report.
///
/// Both labels are resolved during evaluation rather than by the
/// projection, for the same reason a blank axis item is: naming the
/// selection needs the bound cache, which `layout` is not given. Entries
/// appear in `PivotTable::page_field_order()` order.
struct PivotPageSelection {
  std::uint32_t field_index = 0;
  /// The field's display name — the same text a row/column header would
  /// carry for it.
  std::string field_label;
  /// The item the field is showing: a single item's own name, or the
  /// locale's "all items" / "several items" placeholder.
  std::string item_label;
};

/// Snapshot of a single pivot evaluation.
///
/// Storage is heap-owned and self-contained: each `Value` (including any
/// `Text` payload) must outlive the per-evaluation arena that produced it
/// because `GETPIVOTDATA` reads from `PivotTable::last_result_` outside of
/// any specific evaluation's arena lifetime. Do not back any `Value` here
/// with `string_view`s into arena memory.
struct PivotResult {
  /// Row hierarchy: tree of unique row-field values (left-to-right
  /// nesting). Leaves index into the rows of `values`.
  std::vector<AxisHierarchyNode> rows;

  /// Column hierarchy: tree of unique column-field values (top-to-bottom
  /// nesting). Leaves index into the columns of `values`.
  std::vector<AxisHierarchyNode> cols;

  /// Aggregated values. `values[r][c][a]` is the aggregation slot `a` at
  /// row leaf `r` and column leaf `c`.
  std::vector<std::vector<std::vector<Value>>> values;

  /// Per-row subtotals at each subtotal level (parallel to the row
  /// hierarchy).
  std::vector<std::vector<Value>> subtotals;

  /// Metadata-rich row subtotals for layout rendering. `subtotals` remains
  /// as the compact compatibility surface used by existing GETPIVOTDATA
  /// paths; entries here appear in the same order and carry the owning row
  /// path so renderers can position subtotal rows in the hierarchy.
  std::vector<RowSubtotal> row_subtotals;

  /// Metadata-rich column subtotals for layout rendering. Entries appear in
  /// column-hierarchy display order, after each subtotal owner's descendant
  /// leaves.
  std::vector<ColSubtotal> col_subtotals;

  /// Page-axis fields with their resolved selection, in report order.
  /// Empty when the table places no field on the page axis.
  std::vector<PivotPageSelection> page_selections;

  /// Grand total across every aggregation. Defaults to `Blank`.
  Value grand_total = Value::blank();

  /// Grand total per data-field slot. `grand_total` mirrors element 0 for
  /// compatibility with older GETPIVOTDATA paths and single-value callers.
  std::vector<Value> grand_totals;

  /// Per-row-leaf total across every column leaf, re-aggregated from the
  /// underlying records rather than summed from the per-cell aggregates.
  /// `row_leaf_totals[row_leaf][data_field]`. This is what the rendered
  /// right-hand "Grand Total" column shows; summing the row's cells would
  /// be wrong for non-additive functions (Average/Max/Min/StdDev/Var).
  /// Empty when there are no data fields.
  std::vector<std::vector<Value>> row_leaf_totals;

  /// Per-column-leaf total across every row leaf, re-aggregated from the
  /// underlying records. `col_leaf_totals[col_leaf][data_field]`. Mirror of
  /// `row_leaf_totals` for the bottom "Grand Total" row.
  std::vector<std::vector<Value>> col_leaf_totals;

  /// Set when a row field carries a non-Sum custom subtotal: every Sum total then follows the
  /// accumulator model of the other functions instead of chaining the rendered cells.
  bool sum_totals_as_state = false;

  /// Lifetime-stable backing store for any `Value::text` payload appearing
  /// in `values`, `subtotals`, `grand_total`, or axis `identity`. The
  /// evaluator may need to surface text values from the source cache (e.g.
  /// when MAX-ing over a pure-text column); copying the underlying bytes here
  /// decouples the result's lifetime from the cache it was computed against,
  /// satisfying the contract spelled out on this struct's docstring.
  ///
  /// `std::deque` gives pointer/iterator stability across appends so
  /// `string_view`s into earlier entries remain valid as later entries are
  /// pushed.
  std::deque<std::string> text_storage;
};

/// Re-points the `grand_total` mirror at `grand_totals[0]`; a no-op while no slot exists.
inline void sync_grand_total(PivotResult& result) {
  if (!result.grand_totals.empty()) {
    result.grand_total = result.grand_totals[0];
  }
}

}  // namespace formulon::pivot

#endif  // FORMULON_PIVOT_PIVOT_RESULT_H_
