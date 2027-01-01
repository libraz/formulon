
#include "pivot/value_filter_pass.h"

#include <cstddef>
#include <cstdint>
#include <optional>
#include <utility>
#include <vector>

#include "pivot/aggregator.h"
#include "pivot/calculated.h"
#include "pivot/field_lookup.h"
#include "pivot/filter_engine.h"
#include "pivot/hierarchy_builder.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_result.h"
#include "pivot/pivot_table.h"
#include "pivot/pivot_types.h"
#include "value.h"

namespace formulon::pivot {
namespace {

// Maps a subtotal's leaf set (in current, post-filter leaf-position
// space) to `buckets` coordinates via `original_of_position`.
std::vector<std::size_t> to_original_leaves(const std::vector<std::size_t>& leaf_set,
                                            const std::vector<std::size_t>& original_of_position) {
  std::vector<std::size_t> out;
  out.reserve(leaf_set.size());
  for (const std::size_t position : leaf_set) {
    if (position < original_of_position.size()) {
      out.push_back(original_of_position[position]);
    }
  }
  return out;
}

// Writes the totals of `result` from `buckets`. Each total covers a set of row leaves and a set of column leaves, its
// slots taking `function` or else each data field's own.
struct TotalFiller {
  const PivotTable& table;
  const PivotCache& cache;
  const RecordBuckets& buckets;
  PivotResult& result;
  std::vector<RecordIndexSpan> spans;

  // A total with one leaf on an axis chains its records.
  void chain(const std::vector<std::size_t>& rows, const std::vector<std::size_t>& cols,
             const std::optional<Aggregation>& function, std::vector<Value>& out) {
    const RecordIndexView records = make_leaf_set_record_view(buckets, rows, cols, spans);
    for (std::size_t slot = 0; slot < table.data_fields().size() && slot < out.size(); ++slot) {
      const PivotDataField& df = table.data_fields()[slot];
      out[slot] = aggregate_records_or_blank(aggregation_for(function, df), cache, records, df.field_index, result);
    }
  }

  // A total across both axes combines the partials of its rows; a one-axis layout chains. `row_subtotal` is the row
  // subtotal the total belongs to, whose own function may read statistics no function above it keeps.
  void combine(const std::vector<std::size_t>& rows, const std::vector<std::size_t>& cols,
               const std::optional<Aggregation>& function, std::vector<Value>& out,
               const RowSubtotal* row_subtotal = nullptr) {
    if (table.row_field_order().empty() || table.col_field_order().empty()) {
      chain(rows, cols, function, out);
      return;
    }
    for (std::size_t slot = 0; slot < table.data_fields().size() && slot < out.size(); ++slot) {
      const PivotDataField& df = table.data_fields()[slot];
      const MissingStats missing =
          row_subtotal == nullptr ? MissingStats{}
                                  : missing_custom_subtotal_stats(table, row_subtotal->depth, function, df.aggregation);
      out[slot] = aggregate_row_partials_or_blank(aggregation_for(function, df), cache, buckets, rows, cols,
                                                  df.field_index, result, missing);
    }
  }
};

}  // namespace

void fill_totals(const PivotTable& table, const PivotCache& cache, const RecordBuckets& buckets,
                 const std::vector<std::size_t>& row_leaves, const std::vector<std::size_t>& col_leaves,
                 const std::vector<std::vector<std::size_t>>& row_subtotal_leaf_sets,
                 const std::vector<std::vector<std::size_t>>& col_subtotal_leaf_sets, PivotResult& result) {
  if (table.data_fields().empty()) {
    return;
  }
  TotalFiller fill{table, cache, buckets, result, {}};
  std::vector<std::size_t> leaf(1U);

  fill.combine(row_leaves, col_leaves, std::nullopt, result.grand_totals);
  for (std::size_t r = 0; r < result.row_leaf_totals.size() && r < row_leaves.size(); ++r) {
    leaf[0] = row_leaves[r];
    fill.chain(leaf, col_leaves, std::nullopt, result.row_leaf_totals[r]);
  }
  for (std::size_t c = 0; c < result.col_leaf_totals.size() && c < col_leaves.size(); ++c) {
    leaf[0] = col_leaves[c];
    fill.chain(row_leaves, leaf, std::nullopt, result.col_leaf_totals[c]);
  }

  std::vector<std::vector<std::size_t>> col_sets;
  for (std::size_t cs = 0; cs < result.col_subtotals.size() && cs < col_subtotal_leaf_sets.size(); ++cs) {
    ColSubtotal& subtotal = result.col_subtotals[cs];
    col_sets.push_back(to_original_leaves(col_subtotal_leaf_sets[cs], col_leaves));
    for (std::size_t r = 0; r < subtotal.values.size() && r < row_leaves.size(); ++r) {
      leaf[0] = row_leaves[r];
      fill.chain(leaf, col_sets[cs], subtotal.aggregation, subtotal.values[r]);
    }
    fill.combine(row_leaves, col_sets[cs], subtotal.aggregation, subtotal.total);
  }
  for (std::size_t rs = 0; rs < result.row_subtotals.size() && rs < row_subtotal_leaf_sets.size(); ++rs) {
    RowSubtotal& subtotal = result.row_subtotals[rs];
    const std::vector<std::size_t> rows = to_original_leaves(row_subtotal_leaf_sets[rs], row_leaves);
    fill.combine(rows, col_leaves, subtotal.aggregation, subtotal.values, &subtotal);
    for (std::size_t c = 0; c < subtotal.col_values.size() && c < col_leaves.size(); ++c) {
      leaf[0] = col_leaves[c];
      fill.chain(rows, leaf, subtotal.aggregation, subtotal.col_values[c]);
    }
    // Where two subtotals cross, the function is the column subtotal's.
    for (std::size_t cs = 0; cs < subtotal.col_subtotal_values.size() && cs < col_sets.size(); ++cs) {
      fill.combine(rows, col_sets[cs], result.col_subtotals[cs].aggregation, subtotal.col_subtotal_values[cs]);
    }
  }

  // Sum totals are running sums of the rendered cells, not of the records.
  recompute_sum_totals_from_cells(table, result, row_subtotal_leaf_sets, col_subtotal_leaf_sets);
}

namespace {

// Original-`buckets`-space indices of the row/col leaves still standing,
// maintained in lock-step with the subtotal leaf sets (both recompacted by
// the same `keep` mask, at the same point, by every filter application) so
// the re-aggregation can map any leaf position -- a plain leaf or a
// subtotal's leaf set -- back to `buckets` coordinates.
struct ValueFilterState {
  const PivotTable& table;
  const PivotCache& cache;
  const RecordBuckets& buckets;
  PivotResult& result;
  std::vector<std::vector<std::size_t>>& row_subtotal_leaf_sets;
  std::vector<std::vector<std::size_t>>& col_subtotal_leaf_sets;
  const CalculatedPlan& plan;
  bool has_calculated_cells;
  std::vector<std::size_t> surviving_row_leaves;
  std::vector<std::size_t> surviving_col_leaves;
  bool any_applied = false;
  /// Set once a filter kept only items without records.
  bool keep_totals = false;
};

// The value a group of leaves shows for data field `slot`: the fold of its
// cells across the standing cross leaves, a calculated field evaluated over
// the folded Sums. `records` are the group's records, for the functions a
// fold cannot rebuild. `cross` lists every standing cross leaf position.
Value displayed_group_value(const ValueFilterState& state, bool row_axis, const std::vector<std::size_t>& positions,
                            const std::vector<std::size_t>& cross, const RecordIndexView& records, std::size_t slot) {
  return group_slot_value(state.table, state.plan, slot, state.result, [&](std::size_t j) {
    const PivotDataField& df = state.table.data_fields()[j];
    if (state.has_calculated_cells && aggregation_combines_cells(df.aggregation)) {
      return fold_leaf_cells(df.aggregation, state.result, row_axis ? positions : cross, row_axis ? cross : positions,
                             j);
    }
    return records.empty() ? Value::blank()
                           : apply_record_aggregation(df.aggregation, state.cache, records, df.field_index);
  });
}

// Applies the value filter `f` to the leaves of `axis`, pruning the items of
// the field at `depth` in that axis's order. `item_list` is the stored order of the field's items when the report lists
// them in another one, sorted by a value.
void apply_value_filter(ValueFilterState& state, const PivotFilter& f, PivotAxis axis, std::size_t depth,
                        const ManualOrder* item_list) {
  const PivotTable& table = state.table;
  const PivotCache& cache = state.cache;
  const RecordBuckets& buckets = state.buckets;
  PivotResult& result = state.result;
  const std::size_t data_field_count = table.data_fields().size();
  // A value filter names the measure whose aggregate determines ranking.
  // Invalid selectors are deliberately a no-op for filters constructed
  // directly against the C++ model; public binding APIs reject them before
  // mutation.
  if (f.data_field_index >= data_field_count) {
    return;
  }
  const bool row_axis = axis == PivotAxis::Row;
  // `leaf_count` is the number of leaves currently standing on the
  // filtered axis, which is what `result.values` is indexed by along it.
  const std::vector<std::size_t>& axis_leaves = row_axis ? state.surviving_row_leaves : state.surviving_col_leaves;
  const std::vector<std::size_t>& cross_leaves = row_axis ? state.surviving_col_leaves : state.surviving_row_leaves;
  const std::size_t leaf_count = axis_leaves.size();
  if (leaf_count == 0 || cross_leaves.empty()) {
    return;
  }
  const std::vector<AxisLeafGroup> groups =
      row_axis ? axis_leaf_groups_at_depth(result.rows, depth) : axis_leaf_groups_at_depth(result.cols, depth);
  // Each item's score is its own aggregate re-derived from the records,
  // so a non-additive aggregation ranks by the value the item displays.
  const PivotDataField& df = table.data_fields()[f.data_field_index];
  const std::vector<bool>& calculated = state.plan.calculated_slots();
  const bool displayed =
      state.has_calculated_cells || (f.data_field_index < calculated.size() && calculated[f.data_field_index]);
  AxisScores scores;
  scores.scores.assign(groups.size(), 0.0);
  scores.all_blank.assign(groups.size(), true);
  if (item_list != nullptr) {
    scores.stored_at.reserve(groups.size());
    for (const AxisLeafGroup& group : groups) {
      const AxisHierarchyNode& node = *group.node;
      const auto at = node.identity.has_value() ? item_list->find(ItemIdentity{*node.identity, node.identity_is_date})
                                                : std::nullopt;
      scores.stored_at.push_back(at.value_or(static_cast<std::size_t>(-1)));
    }
  }
  std::vector<bool> has_records(groups.size(), false);
  std::vector<RecordIndexSpan> spans;
  const std::vector<std::size_t> cross = displayed ? identity_indices(cross_leaves.size()) : std::vector<std::size_t>();
  std::vector<std::size_t> positions;
  std::vector<std::size_t> group_leaves;
  for (std::size_t g = 0; g < groups.size(); ++g) {
    positions.clear();
    group_leaves.clear();
    for (std::size_t i = groups[g].first_leaf; i < groups[g].first_leaf + groups[g].leaf_count && i < leaf_count; ++i) {
      positions.push_back(i);
      group_leaves.push_back(axis_leaves[i]);
    }
    const RecordIndexView records = make_leaf_set_record_view(buckets, row_axis ? group_leaves : cross_leaves,
                                                              row_axis ? cross_leaves : group_leaves, spans);
    has_records[g] = !records.empty();
    Value value = Value::blank();
    if (displayed) {
      value = displayed_group_value(state, row_axis, positions, cross, records, f.data_field_index);
    } else if (!records.empty()) {
      value = apply_record_aggregation(df.aggregation, cache, records, df.field_index);
    }
    if (const auto n = numeric_aggregate_value(value)) {
      scores.scores[g] = *n;
      scores.all_blank[g] = false;
    } else if (records.empty()) {
      // An item listed without data compares as 0.
      scores.all_blank[g] = false;
    }
  }
  const auto keep_or = build_grouped_value_filter_keep(f, groups, scores, leaf_count);
  if (!keep_or) {
    return;
  }
  const std::vector<bool>& keep = *keep_or;
  bool kept_any = false;
  bool kept_data = false;
  for (std::size_t g = 0; g < groups.size(); ++g) {
    const std::size_t first = groups[g].first_leaf;
    if (first < keep.size() && keep[first]) {
      kept_any = true;
      kept_data = kept_data || has_records[g];
    }
  }
  state.keep_totals = state.keep_totals || (kept_any && !kept_data);
  // Prune the hierarchy: leaves survive when `keep[leaf] == true` and
  // interior nodes survive when at least one descendant leaf does. Then
  // re-express every leaf-indexed structure in the surviving-leaf index
  // space, preserving DFS order.
  if (row_axis) {
    prune_top_level(result.rows, keep);
    compact_leaf_axis(result, keep, LeafAxis::Row, state.row_subtotal_leaf_sets, state.col_subtotal_leaf_sets);
    keep_marked(state.surviving_row_leaves, keep);
  } else {
    prune_top_level(result.cols, keep);
    compact_leaf_axis(result, keep, LeafAxis::Col, state.row_subtotal_leaf_sets, state.col_subtotal_leaf_sets);
    keep_marked(state.surviving_col_leaves, keep);
  }
  state.any_applied = true;
}

}  // namespace

std::optional<std::pair<PivotAxis, std::size_t>> value_filter_target(const PivotTable& table, std::size_t field_index) {
  for (const PivotAxis axis : {PivotAxis::Row, PivotAxis::Col}) {
    const std::vector<std::uint32_t>& order =
        axis == PivotAxis::Col ? table.col_field_order() : table.row_field_order();
    if (const auto depth = field_position_in_order(order, field_index)) {
      return std::pair<PivotAxis, std::size_t>{axis, *depth};
    }
  }
  return std::nullopt;
}

bool apply_value_filters(const PivotTable& table, const PivotCache& cache, const RecordBuckets& buckets,
                         std::size_t row_leaf_count, std::size_t col_leaf_count, PivotResult& result,
                         std::vector<std::vector<std::size_t>>& row_subtotal_leaf_sets,
                         std::vector<std::vector<std::size_t>>& col_subtotal_leaf_sets, const CalculatedPlan& plan,
                         bool has_calculated_cells, const std::vector<HierLevel>& row_levels,
                         const std::vector<HierLevel>& col_levels) {
  ValueFilterState state{
      table, cache, buckets, result, row_subtotal_leaf_sets, col_subtotal_leaf_sets, plan, has_calculated_cells,
      {},    {}};
  state.surviving_row_leaves = identity_indices(row_leaf_count);
  state.surviving_col_leaves = identity_indices(col_leaf_count);

  // Each filter prunes what the previous ones left, in document order.
  if (!table.data_fields().empty()) {
    for (const PivotFilter& f : table.active_filters()) {
      if (!is_value_filter_type(f.type)) {
        continue;  // Caption and date filters are applied per record.
      }
      // An unresolved filter has no field to act on: the no-op promised by
      // `PreparedRecordFilter`, never a fallback to the innermost axis field.
      const std::optional<std::size_t> field_index = filter_field_index(table, f);
      if (!field_index.has_value()) {
        continue;
      }
      if (const auto target = value_filter_target(table, *field_index)) {
        const std::vector<HierLevel>& levels = target->first == PivotAxis::Row ? row_levels : col_levels;
        const ManualOrder* item_list = target->second < levels.size() ? levels[target->second].item_list : nullptr;
        apply_value_filter(state, f, target->first, target->second, item_list);
      }
    }
  }
  // A filter that keeps only empty items leaves the report's totals standing.
  if (!state.any_applied || state.keep_totals) {
    return false;
  }
  fill_totals(table, cache, buckets, state.surviving_row_leaves, state.surviving_col_leaves, row_subtotal_leaf_sets,
              col_subtotal_leaf_sets, result);
  return true;
}

}  // namespace formulon::pivot
