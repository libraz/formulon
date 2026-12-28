//
// Pivot evaluator orchestration. Produces the `PivotResult` that
// GETPIVOTDATA resolves label/data tuples against and that the layout
// projects into cells.
//
// This translation unit owns the eight-step pipeline:
//
//   1. validate cache_id + data field bounds;
//   2. filter records (manual + axis label/date filters);
//   3. build the row / col hierarchies and bucket surviving records by
//      (row_leaf, col_leaf);
//   4. aggregate per (row_leaf, col_leaf, data_field);
//   5. emit row / col / row x col subtotals;
//   6. emit grand totals;
//   7. apply value-axis filters;
//   8. apply show-values-as transforms.
//
// The heavy lifting lives in sibling TUs (`aggregator`, `filter_engine`,
// `hierarchy_builder`, `value_filter_pass`, `show_values_as`); the routines here are just
// glue.

#include "pivot/pivot_evaluator.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <map>
#include <memory>
#include <optional>
#include <set>
#include <string>
#include <string_view>
#include <unordered_map>
#include <utility>
#include <vector>

#include "eval/eval_profile_scope.h"
#include "eval/text_format/number_format.h"
#include "num_fmt_locale.h"
#include "pivot/aggregator.h"
#include "pivot/calculated.h"
#include "pivot/field_grouping.h"
#include "pivot/field_lookup.h"
#include "pivot/filter_engine.h"
#include "pivot/hierarchy_builder.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_index.h"
#include "pivot/pivot_locale.h"
#include "pivot/pivot_result.h"
#include "pivot/pivot_table.h"
#include "pivot/pivot_types.h"
#include "pivot/record_access.h"
#include "pivot/show_values_as.h"
#include "pivot/value_filter_pass.h"
#include "pivot/value_order.h"
#include "styles.h"
#include "utils/checked_mul.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/resource_budget.h"
#include "utils/status_macros.h"
#include "utils/xsd_bool.h"
#include "value.h"

namespace formulon::pivot {
namespace {

/// The data-field slot a value sort on field `pivot_field_index` orders its items by.
std::optional<std::size_t> resolve_value_sort(const PivotTable& table, std::uint32_t pivot_field_index) {
  if (pivot_field_index >= table.fields().size()) {
    return std::nullopt;
  }
  const std::string& by_field = table.fields()[pivot_field_index].sort.by_field;
  if (by_field.empty()) {
    return std::nullopt;
  }
  return find_value_sort_data_field(table, by_field);
}

/// Whether the field carries `multipleItemSelectionAllowed="1"` (Excel's "Select Multiple Items").
bool allows_multiple_item_selection(const PivotField& field) {
  for (const auto& attr : field.passthrough_attrs) {
    if (attr.first == "multipleItemSelectionAllowed") {
      return parse_xsd_bool(attr.second, false);
    }
  }
  return false;
}

/// Names what a page (report filter) field is currently showing.
///
/// Settled here rather than in the projection for the same reason a blank
/// axis item is: the answer comes from the bound cache, which `layout` is
/// never handed. An item built by cache index has no name until a load
/// resolves it, so labels are read through `pivot_item_label`.
///
/// Excel records the selection two different ways and both are honoured:
/// a single chosen item as `<pageField item="N">`, and any wider selection
/// as visibility flags on the field's own items, where one visible item
/// still reads as several unless the field allows multiple selection. A field that hides
/// nothing is unfiltered, which is also what an empty item list means — a
/// table assembled in memory lists items only once something filters them.
std::string page_item_label(const PivotCache& cache, std::size_t field_index, const PivotField& field,
                            std::optional<std::uint32_t> selected, bool subtotal_hidden_items,
                            const PivotLayoutOptions& options) {
  const auto label_of = [&](const PivotItem& item) {
    if (item_has_caption(item)) {
      return item.caption;
    }
    std::string label = pivot_item_label(cache, field_index, item);
    return label.empty() ? options.blank_item_label : label;
  };
  if (selected.has_value() && *selected < field.items.size()) {
    return label_of(field.items[*selected]);
  }
  const PivotItem* only_visible = nullptr;
  std::size_t visible_count = 0;
  for (const PivotItem& item : field.items) {
    if (!item.visible) {
      continue;
    }
    ++visible_count;
    only_visible = &item;
  }
  // Hidden items still count, so the field reads as unfiltered.
  if (visible_count == field.items.size() || subtotal_hidden_items) {
    return options.all_pages_label;
  }
  // One visible item names itself only under multipleItemSelectionAllowed; otherwise Excel reads it as multiple.
  if (visible_count == 1U && only_visible != nullptr && allows_multiple_item_selection(field)) {
    return label_of(*only_visible);
  }
  return options.multiple_items_label;
}

void resolve_page_selections(const PivotTable& table, const PivotCache& cache, const PivotLayoutOptions& options,
                             PivotResult& result) {
  const std::vector<std::uint32_t> order = table.page_field_order();
  result.page_selections.reserve(order.size());
  for (const std::uint32_t field_index : order) {
    const PivotField& field = table.fields()[field_index];
    const PivotPageField* page = table.find_page_field(field_index);
    const std::optional<std::uint32_t> selected = page != nullptr ? page->item_index : std::nullopt;
    result.page_selections.push_back(PivotPageSelection{
        field_index, pivot_field_display_name(field),
        page_item_label(cache, field_index, field, selected, table.subtotal_hidden_items(), options)});
  }
}

/// Sets `level`'s label formats to the ones the numeric items of field
/// `field_index` are labelled with (`item_num_fmt`), resolved against `styles`
/// when given (custom record first) and otherwise as built-in formats shown in
/// `profile`'s locale. Empty for General and for an id neither resolves.
void set_item_number_format(HierLevel& level, const PivotTable& table, const PivotCache& cache, std::size_t field_index,
                            ExcelProfile profile, const StylesTable* styles) {
  const ItemNumFmt formats = item_num_fmt(table, cache, field_index, styles, profile);
  if (formats.time_id.has_value()) {
    level.time_item_num_fmt_id = formats.time_id;
    for (const DateItemParts parts : {DateItemParts::kDays, DateItemParts::kTime, DateItemParts::kBoth}) {
      level.part_number_formats[static_cast<std::size_t>(parts)] =
          std::string(localized_builtin_num_fmt(date_item_num_fmt_id(parts, *formats.time_id), profile));
    }
  }
  const std::optional<std::uint16_t>& id = formats.id;
  if (!id.has_value()) {
    return;
  }
  if (const NumFmtRecord* record = styles != nullptr ? custom_num_fmt_record(*styles, *id) : nullptr) {
    level.number_format = std::string(num_fmt_record_code(*styles, *record).value_or(std::string_view{}));
    return;
  }
  level.number_format = std::string(localized_builtin_num_fmt(*id, profile));
  level.number_format_builtin_id = *id;
}

/// One subtotal spec per selected custom function of the field at `depth` in
/// `field_order`; a single empty spec (the data field's own aggregation) when
/// there is none.
std::vector<std::optional<Aggregation>> subtotal_specs(const PivotTable& table,
                                                       const std::vector<std::uint32_t>& field_order,
                                                       std::size_t depth) {
  std::vector<std::optional<Aggregation>> specs;
  if (depth < field_order.size()) {
    const std::uint32_t group_fi = field_order[depth];
    if (group_fi < table.fields().size()) {
      for (const SubtotalFn fn : ordered_subtotal_fns(table.fields()[group_fi])) {
        specs.push_back(aggregation_from_subtotal_fn(fn));
      }
    }
  }
  if (specs.empty()) {
    specs.push_back(std::nullopt);
  }
  return specs;
}

// The item `item` renders: its cache binding, else the shared item its name spells.
std::optional<ItemIdentity> item_identity_for_detail(const PivotCache& cache, std::size_t field_index,
                                                     const PivotItem& item) {
  if (std::optional<ItemIdentity> bound = pivot_item_identity(cache, field_index, item)) {
    return bound;
  }
  if (item.has_cache_index || item.name.empty() || field_index >= cache.fields().size()) {
    return std::nullopt;
  }
  const std::vector<Value>& shared = cache.fields()[field_index].shared_items;
  for (std::size_t k = 0; k < shared.size(); ++k) {
    if (display_string(shared[k]) == item.name) {
      return shared_item_identity(cache, field_index, k);
    }
  }
  return std::nullopt;
}

// Whether field `field_index` holds a date item: a shared item, or an inline record value, the cache holds as a date.
bool field_holds_dates(const PivotCache& cache, std::size_t field_index) {
  if (field_index >= cache.fields().size()) {
    return false;
  }
  const PivotCacheField& field = cache.fields()[field_index];
  if (std::any_of(field.shared_item_is_date.begin(), field.shared_item_is_date.end(), [](bool d) { return d; })) {
    return true;
  }
  return std::any_of(cache.records().begin(), cache.records().end(),
                     [&](const PivotCacheRecord& record) { return cell_is_date_value(cache, record, field_index); });
}

/// Copy of `env` with the clock pinned, so one evaluation reads the time once.
PivotFilterEnv pin_filter_env(const PivotFilterEnv& env) {
  PivotFilterEnv resolved_env = env;
  if (!resolved_env.pinned_now.has_value()) {
    resolved_env.pinned_now = date_time::host_civil_time();
  }
  return resolved_env;
}

/// Cache record indices that pass `record_filter`, in Excel's compacted order.
std::vector<std::size_t> surviving_record_indices(const PivotCache& cache, const PreparedRecordFilter& record_filter) {
  // Excel compacts the record order in one forward pass: a filtered entry is
  // replaced by the current last one and the slot is checked again.
  std::vector<std::size_t> surviving = identity_indices(cache.records().size());
  for (std::size_t i = 0; i < surviving.size();) {
    if (record_filter.passes(cache.records()[surviving[i]])) {
      ++i;
      continue;
    }
    surviving[i] = surviving.back();
    surviving.pop_back();
  }
  return surviving;
}

/// Builds `HierLevel`s and owns the per-field maps they point into.
///
/// `manual_order_cache` backs `HierLevel::manual_order` for every field
/// with `SortSpec::manual` set: a value->document-position map built
/// once per field (from `<items>`'s authored `x=` cache indices, not
/// from label text) and reused across every hierarchy level that field
/// occupies. It has to outlive the levels, so the builder must outlive them;
/// `unordered_map` element references stay valid across further insertions.
class LevelBuilder {
 public:
  LevelBuilder(const PivotTable& table, const PivotTable& source, const PivotCache& cache,
               const PivotLayoutOptions& options, const PivotFilterEnv& env)
      : table_(table), source_(source), cache_(cache), options_(options), env_(env) {}
  LevelBuilder(const LevelBuilder&) = delete;
  LevelBuilder& operator=(const LevelBuilder&) = delete;

  HierLevel level_for(std::uint32_t fi) {
    const bool manual = fi < table_.fields().size() && table_.fields()[fi].sort.manual;
    const bool ascending = fi >= table_.fields().size() || table_.fields()[fi].sort.ascending;
    HierLevel level{fi, ascending, resolve_value_sort(source_, fi), manual ? manual_order_for(fi) : nullptr};
    level.captions = captions_for(fi);
    level.show_detail = details_for(fi);
    if (fi < cache_.fields().size() && has_group_items(cache_.fields()[fi])) {
      level.group_items = &cache_.fields()[fi].field_group->group_items;
    } else {
      set_item_number_format(level, table_, cache_, fi, options_.profile, env_.styles);
      level.numbers_draw_general = field_holds_dates(cache_, fi);
    }
    return level;
  }

 private:
  const ManualOrder* manual_order_for(std::uint32_t fi) {
    if (auto it = manual_order_cache_.find(fi); it != manual_order_cache_.end()) {
      return &it->second;
    }
    ManualOrder positions;
    if (fi < table_.fields().size()) {
      const std::vector<PivotItem>& items = table_.fields()[fi].items;
      for (std::size_t i = 0; i < items.size(); ++i) {
        if (const std::optional<ItemIdentity> key = pivot_item_identity(cache_, fi, items[i])) {
          positions.add(*key, i);
        }
      }
    }
    positions.finish();
    return &manual_order_cache_.emplace(fi, std::move(positions)).first->second;
  }

  // Item captions, keyed like `manual_order_cache_` by the item each
  // renames. Hidden-item matching and ordering keep the original value.
  const std::map<ItemIdentity, std::string, ItemIdentityLess>* captions_for(std::uint32_t fi) {
    if (auto it = caption_cache_.find(fi); it != caption_cache_.end()) {
      return it->second.empty() ? nullptr : &it->second;
    }
    std::map<ItemIdentity, std::string, ItemIdentityLess> captions;
    if (fi < table_.fields().size()) {
      for (const PivotItem& item : table_.fields()[fi].items) {
        if (!item_has_caption(item)) {
          continue;
        }
        if (const std::optional<ItemIdentity> key = pivot_item_identity(cache_, fi, item)) {
          captions.emplace(*key, item.caption);
        }
      }
    }
    const auto& stored = caption_cache_.emplace(fi, std::move(captions)).first->second;
    return stored.empty() ? nullptr : &stored;
  }

  // Each item's `show_detail`, keyed the same way, for a field with a
  // collapsed item or default marker; the layout reads it off the nodes.
  const std::map<ItemIdentity, bool, ItemIdentityLess>* details_for(std::uint32_t fi) {
    if (auto it = detail_cache_.find(fi); it != detail_cache_.end()) {
      return it->second.empty() ? nullptr : &it->second;
    }
    std::map<ItemIdentity, bool, ItemIdentityLess> details;
    if (fi < table_.fields().size()) {
      const PivotField& field = table_.fields()[fi];
      const auto collapsed_item = [](const PivotItem& item) { return !item.show_detail; };
      const auto collapsed_marker = [](const PivotMarkerItem& marker) {
        return marker.type == "default" && !marker.show_detail;
      };
      if (std::any_of(field.items.begin(), field.items.end(), collapsed_item) ||
          std::any_of(field.marker_items.begin(), field.marker_items.end(), collapsed_marker)) {
        for (const PivotItem& item : field.items) {
          if (const std::optional<ItemIdentity> key = item_identity_for_detail(cache_, fi, item)) {
            details.emplace(*key, item.show_detail);
          }
        }
      }
    }
    const auto& stored = detail_cache_.emplace(fi, std::move(details)).first->second;
    return stored.empty() ? nullptr : &stored;
  }

  const PivotTable& table_;
  const PivotTable& source_;
  const PivotCache& cache_;
  const PivotLayoutOptions& options_;
  const PivotFilterEnv& env_;
  std::unordered_map<std::uint32_t, ManualOrder> manual_order_cache_;
  std::unordered_map<std::uint32_t, std::map<ItemIdentity, std::string, ItemIdentityLess>> caption_cache_;
  std::unordered_map<std::uint32_t, std::map<ItemIdentity, bool, ItemIdentityLess>> detail_cache_;
};

/// One `HierLevel` per field of `field_order`.
std::vector<HierLevel> build_levels(LevelBuilder& builder, const std::vector<std::uint32_t>& field_order) {
  std::vector<HierLevel> levels;
  levels.reserve(field_order.size());
  for (std::uint32_t fi : field_order) {
    levels.push_back(builder.level_for(fi));
  }
  return levels;
}

/// Inserts every surviving record into the row / col trees, remembering the
/// leaf it lands on (row + col). Indices are looked up after finalisation so we
/// don't need to walk the tree a second time during aggregation.
void insert_record_paths(const PivotCache& cache, const PivotLayoutOptions& options, const PivotFilterEnv& resolved_env,
                         const std::vector<std::size_t>& surviving, const std::vector<HierLevel>& row_levels,
                         const std::vector<HierLevel>& col_levels, HierNode& row_tree, HierNode& col_tree,
                         std::vector<HierNode*>& row_leaves_for_record, std::vector<HierNode*>& col_leaves_for_record) {
  for (std::size_t i = 0; i < surviving.size(); ++i) {
    const PivotCacheRecord& rec = cache.records()[surviving[i]];
    if (!row_levels.empty()) {
      row_leaves_for_record[i] = insert_path(cache, row_levels, rec, surviving[i], row_tree, options.blank_item_label,
                                             resolved_env.date1904, options.profile);
    }
    if (!col_levels.empty()) {
      col_leaves_for_record[i] = insert_path(cache, col_levels, rec, surviving[i], col_tree, options.blank_item_label,
                                             resolved_env.date1904, options.profile);
    }
  }
}

/// Adds the calculated items and the `showAll` items no surviving record carries.
void add_recordless_items(const PivotTable& table, const PivotCache& cache, const PivotLayoutOptions& options,
                          const PivotFilterEnv& resolved_env, const PreparedRecordFilter& record_filter,
                          const std::vector<std::size_t>& surviving, HierNode& row_tree,
                          const std::vector<HierLevel>& row_levels, HierNode& col_tree,
                          const std::vector<HierLevel>& col_levels) {
  // Calculated items, and the items of a `showAll` field no surviving record
  // carries, are drawn without records. A `showAll` item still obeys its own
  // field's filters: it is shown iff a surviving record would pass with it.
  // `probe` is the caller's per-field scratch record: each call rewrites the same
  // three slots, so it is copied from the first surviving record only once.
  const auto passes_own_filters = [&](std::size_t field_index, std::size_t shared_index,
                                      std::optional<PivotCacheRecord>& probe) {
    if (surviving.empty()) {
      return true;
    }
    if (!probe.has_value()) {
      probe = cache.records()[surviving.front()];
    }
    if (field_index >= probe->cells.size()) {
      return true;
    }
    probe->cells[field_index] = Value::number(static_cast<double>(shared_index));
    if (field_index < probe->cell_is_index.size()) {
      probe->cell_is_index[field_index] = true;
    }
    if (field_index < probe->cell_is_date.size()) {
      probe->cell_is_date[field_index] = false;
    }
    return record_filter.passes(*probe);
  };
  // Whether level `depth` of `levels` is a field of the cache and the table whose items are not grouped.
  const auto lists_items = [&](const std::vector<HierLevel>& levels, std::size_t depth) {
    const std::uint32_t fi = levels[depth].field_index;
    return fi < cache.fields().size() && fi < table.fields().size() && !has_group_items(cache.fields()[fi]);
  };
  const auto hidden_items = [&](std::uint32_t fi) {
    std::set<ItemIdentity, ItemIdentityLess> hidden;
    for (const PivotItem& item : table.fields()[fi].items) {
      if (!item.visible) {
        if (const std::optional<ItemIdentity> key = pivot_item_identity(cache, fi, item)) {
          hidden.insert(*key);
        }
      }
    }
    return hidden;
  };
  const auto recordless_items = [&](const std::vector<HierLevel>& levels) {
    std::vector<std::vector<RecordlessItem>> items(levels.size());
    for (std::size_t depth = 0; depth < levels.size(); ++depth) {
      if (!lists_items(levels, depth)) {
        continue;
      }
      const std::uint32_t fi = levels[depth].field_index;
      const PivotCacheField& cache_field = cache.fields()[fi];
      const PivotField& field = table.fields()[fi];
      const std::set<ItemIdentity, ItemIdentityLess> hidden = hidden_items(fi);
      std::optional<PivotCacheRecord> probe;
      for (std::size_t k = 0; k < cache_field.shared_items.size(); ++k) {
        const bool calculated =
            k < cache_field.shared_item_is_calculated.size() && cache_field.shared_item_is_calculated[k];
        const ItemIdentity key = shared_item_identity(cache, fi, k);
        if ((!calculated && !field.show_all) || hidden.count(key) != 0 ||
            (!calculated && !passes_own_filters(fi, k, probe))) {
          continue;
        }
        items[depth].push_back(RecordlessItem{key, calculated});
      }
    }
    return items;
  };
  // Below a `showAll` item without records: every item neither hidden nor missing, missing ones too under `showAll`.
  const auto show_all_fill = [&](const std::vector<HierLevel>& levels) {
    ShowAllFill fill(levels.size());
    for (std::size_t depth = 0; depth < levels.size(); ++depth) {
      if (!lists_items(levels, depth) || cache.fields()[levels[depth].field_index].shared_items.empty()) {
        continue;
      }
      const std::uint32_t fi = levels[depth].field_index;
      const PivotCacheField& cache_field = cache.fields()[fi];
      const std::set<ItemIdentity, ItemIdentityLess> hidden = hidden_items(fi);
      std::vector<RecordlessItem>& listed = fill[depth].emplace();
      for (std::size_t k = 0; k < cache_field.shared_items.size(); ++k) {
        const bool missing = k < cache_field.shared_item_is_missing.size() && cache_field.shared_item_is_missing[k];
        const bool calculated =
            k < cache_field.shared_item_is_calculated.size() && cache_field.shared_item_is_calculated[k];
        const ItemIdentity key = shared_item_identity(cache, fi, k);
        if ((missing && !table.fields()[fi].show_all) || hidden.count(key) != 0) {
          continue;
        }
        listed.push_back(RecordlessItem{key, calculated});
      }
    }
    return fill;
  };
  add_recordless_nodes(row_tree, row_levels, recordless_items(row_levels), show_all_fill(row_levels),
                       options.blank_item_label, resolved_env.date1904, options.profile);
  add_recordless_nodes(col_tree, col_levels, recordless_items(col_levels), show_all_fill(col_levels),
                       options.blank_item_label, resolved_env.date1904, options.profile);
}

/// Populates the value-sort keys of both hierarchies.
void assign_hierarchy_value_sort_keys(const PivotTable& table, const PivotCache& cache, const CalculatedPlan& plan,
                                      HierNode& row_tree, const std::vector<HierLevel>& row_levels, HierNode& col_tree,
                                      const std::vector<HierLevel>& col_levels, PivotResult& result) {
  // A non-empty SortSpec::by_field orders siblings by the aggregate of the
  // named value field rather than by their display labels. Populate those
  // keys before finalising either hierarchy so leaf indices, values, and the
  // rendered axis all receive the same permutation.
  auto assign_value_sort_keys = [&](auto&& self, HierNode& node, const std::vector<HierLevel>& levels,
                                    std::size_t depth) -> void {
    if (depth >= levels.size()) {
      return;
    }
    const HierLevel& level = levels[depth];
    const std::optional<std::size_t> slot = level.value_sort_slot;
    const bool by_value = slot.has_value();
    std::map<ItemIdentity, Value, ItemIdentityLess> real_keys;
    for (auto& [key, child] : node.children) {
      if (by_value && !child.calculated) {
        // An item sorts by the value its row or column shows, a calculated field's included.
        const std::vector<std::size_t>& records = child.record_indices;
        child.value_sort_key = group_slot_value(table, plan, *slot, result, [&](std::size_t j) {
          const PivotDataField& df = table.data_fields()[j];
          return apply_record_aggregation(df.aggregation, cache, records, df.field_index);
        });
        real_keys.emplace(key, *child.value_sort_key);
      }
      self(self, child, levels, depth + 1U);
    }
    // A calculated item sorts by its formula over the keys of the items it names.
    for (auto& [key, child] : node.children) {
      if (by_value && child.calculated) {
        child.value_sort_key = plan.item_sort_key(level.field_index, key, real_keys);
      }
    }
  };
  assign_value_sort_keys(assign_value_sort_keys, row_tree, row_levels, 0U);
  assign_value_sort_keys(assign_value_sort_keys, col_tree, col_levels, 0U);
}

/// Flattens both hierarchies into `result` and resolves the page selections.
void finalize_axes(const PivotTable& table, const PivotCache& cache, const PivotLayoutOptions& options,
                   HierNode& row_tree, const std::vector<HierLevel>& row_levels, HierNode& col_tree,
                   const std::vector<HierLevel>& col_levels, std::vector<HierNode*>& row_leaves,
                   std::vector<HierNode*>& col_leaves, PivotResult& result) {
  result.sum_totals_as_state = sum_totals_follow_accumulator(table);
  finalize_hierarchy(row_tree, row_levels, 0U, result.rows, row_leaves, result.text_storage);
  finalize_hierarchy(col_tree, col_levels, 0U, result.cols, col_leaves, result.text_storage);
  resolve_page_selections(table, cache, options, result);
}

/// Refuses a (row_leaf x col_leaf) matrix too large to allocate.
Expected<void, Error> check_result_cell_budget(std::size_t row_leaf_count, std::size_t col_leaf_count) {
  // Guards on the dense (row_leaf x col_leaf) matrices, evaluated BEFORE
  // the first dense allocation so a pathological high-cardinality cache
  // cannot commit a huge allocation first:
  //   * checked multiplication — on 32-bit `size_t` (WASM) the product can
  //     wrap, leaving the nested vectors inconsistent and downstream code
  //     indexing past their end;
  //   * result-cell budget — even a non-wrapping product can describe a
  //     matrix far past anything a real pivot produces.
  // The checked product keeps `kFunctionOverflow` for a `size_t` wrap; the
  // budget refuses an oversized matrix with `kSecurityResourceLimit`.
  ASSIGN_OR_RETURN(std::size_t value_count, checked_mul_size_t(row_leaf_count, col_leaf_count));
  ResourceBudget result_cell_budget(kMaxPivotResultCells, "pivot_result_cells");
  RETURN_IF_ERROR(result_cell_budget.consume(static_cast<std::uint64_t>(value_count)));
  return {};
}

/// Buckets surviving record indices by (row_leaf, col_leaf):
/// `[row_leaf][col_leaf]` -> indices into `cache.records()`.
RecordBuckets bucket_records(std::size_t row_leaf_count, std::size_t col_leaf_count,
                             const std::vector<std::size_t>& surviving, const std::vector<HierLevel>& row_levels,
                             const std::vector<HierLevel>& col_levels,
                             const std::vector<HierNode*>& row_leaves_for_record,
                             const std::vector<HierNode*>& col_leaves_for_record) {
  RecordBuckets buckets(row_leaf_count, std::vector<std::vector<std::size_t>>(col_leaf_count));

  for (std::size_t i = 0; i < surviving.size(); ++i) {
    const std::size_t r = row_levels.empty() ? 0 : row_leaves_for_record[i]->leaf_index;
    const std::size_t c = col_levels.empty() ? 0 : col_leaves_for_record[i]->leaf_index;
    buckets[r][c].push_back(surviving[i]);
  }
  return buckets;
}

/// 4. Aggregates per (row_leaf, col_leaf, data_field). The dense-matrix
/// guard already validated `row_leaf_count * col_leaf_count`.
void aggregate_cell_values(const PivotTable& table, const PivotCache& cache, const RecordBuckets& buckets,
                           std::size_t row_leaf_count, std::size_t col_leaf_count, PivotResult& result) {
  const std::size_t data_field_count = table.data_fields().size();
  result.values.assign(row_leaf_count, std::vector<std::vector<Value>>(col_leaf_count));
  for (std::size_t r = 0; r < row_leaf_count; ++r) {
    for (std::size_t c = 0; c < col_leaf_count; ++c) {
      result.values[r][c].reserve(data_field_count);
      const std::vector<std::size_t>& records = buckets[r][c];
      for (const PivotDataField& df : table.data_fields()) {
        result.values[r][c].push_back(
            aggregate_records_or_blank(df.aggregation, cache, RecordIndexView(records), df.field_index, result));
      }
    }
  }
}

/// Fills the cells on calculated items; true when there are any.
bool fill_calculated_item_cells(const PivotCache& cache, const CalculatedPlan& plan, HierNode& row_tree,
                                const std::vector<HierLevel>& row_levels, HierNode& col_tree,
                                const std::vector<HierLevel>& col_levels, PivotResult& result) {
  // Cells on a calculated item have no records; they are the item's formula
  // over the cells of the items it names.
  bool has_calculated_cells = false;
  if (!cache.calculated_items().empty()) {
    const AxisLeafPaths row_paths = collect_leaf_paths(row_tree, row_levels);
    const AxisLeafPaths col_paths = collect_leaf_paths(col_tree, col_levels);
    has_calculated_cells = plan.fill_item_cells(result, row_paths, col_paths);
  }
  return has_calculated_cells;
}

/// 4b. Per-leaf totals across the opposite axis, re-aggregated from the
/// records themselves. Non-additive aggregations (Average/Max/Min/StdDev/
/// Var) cannot be recovered by summing the per-cell aggregates, so the
/// rendered "Grand Total" row/column reads these instead. Computed from
/// the pre-value-filter buckets; the value-filter step compacts
/// them in lock-step with `result.values`.
void compute_leaf_totals(const PivotTable& table, const PivotCache& cache, const RecordBuckets& buckets,
                         std::size_t row_leaf_count, std::size_t col_leaf_count,
                         const std::vector<std::size_t>& all_row_leaves, const std::vector<std::size_t>& all_col_leaves,
                         PivotResult& result) {
  const std::size_t data_field_count = table.data_fields().size();
  if (data_field_count > 0) {
    result.row_leaf_totals.assign(row_leaf_count, std::vector<Value>(data_field_count, Value::blank()));
    std::vector<RecordIndexSpan> spans;
    for (std::size_t r = 0; r < row_leaf_count; ++r) {
      const RecordIndexView records = make_leaf_set_record_view(buckets, r, all_col_leaves, spans);
      for (std::size_t df_idx = 0; df_idx < data_field_count; ++df_idx) {
        const PivotDataField& df = table.data_fields()[df_idx];
        result.row_leaf_totals[r][df_idx] =
            aggregate_records_or_blank(df.aggregation, cache, records, df.field_index, result);
      }
    }
    result.col_leaf_totals.assign(col_leaf_count, std::vector<Value>(data_field_count, Value::blank()));
    for (std::size_t c = 0; c < col_leaf_count; ++c) {
      const RecordIndexView records = make_leaf_set_record_view(buckets, all_row_leaves, c, spans);
      for (std::size_t df_idx = 0; df_idx < data_field_count; ++df_idx) {
        const PivotDataField& df = table.data_fields()[df_idx];
        result.col_leaf_totals[c][df_idx] =
            aggregate_records_or_blank(df.aggregation, cache, records, df.field_index, result);
      }
    }
  }
}

/// 5. Row-direction subtotals.
///
/// Walk the row hierarchy; at each non-leaf level whose field
/// `shows_subtotals`, aggregate the union of all
/// descendant leaves' records, once per custom function or else with each
/// data field's own aggregation. Column-axis subtotals follow separately.
///
/// The flat-list shape (`subtotals[i]` is one row of the result, no
/// tree mirror) is convenient for GETPIVOTDATA, which addresses
/// subtotals by the sequence in which they appear when walking the row
/// hierarchy in document order.
void compute_row_subtotals(const PivotTable& table, const PivotCache& cache, const RecordBuckets& buckets,
                           HierNode& row_tree, const std::vector<HierLevel>& row_levels, std::size_t col_leaf_count,
                           const std::vector<std::size_t>& all_col_leaves, bool both_axes, PivotResult& result,
                           std::vector<std::vector<std::size_t>>& row_subtotal_leaf_sets) {
  const std::size_t data_field_count = table.data_fields().size();
  if (!row_levels.empty() && data_field_count > 0) {
    std::vector<std::size_t> stack_row_leaves;  // current path's leaf indices
    std::vector<std::vector<Value>>& subtotals = result.subtotals;

    walk_subtotal_tree(
        row_tree, row_levels, table, stack_row_leaves,
        [&](const std::vector<std::string>& labels, std::size_t depth, std::size_t collected_start,
            const std::vector<std::size_t>& leaves) {
          // Row leaves outer, column leaves inner: the numeric results depend on this order.
          const std::vector<std::size_t> subtotal_rows(leaves.begin() + static_cast<std::ptrdiff_t>(collected_start),
                                                       leaves.end());
          std::vector<RecordIndexSpan> all_spans;
          const RecordIndexView all_records =
              make_leaf_set_record_view(buckets, subtotal_rows, all_col_leaves, all_spans);
          const LeafRecordViews col_records = per_col_leaf_record_views(buckets, subtotal_rows, all_col_leaves);
          // A row field with explicit custom subtotal functions emits one
          // subtotal row per selected function; otherwise a single default
          // subtotal uses each data field's own summary function. An empty
          // optional in `specs` marks the default (per-data-field) case.
          const std::vector<std::optional<Aggregation>> specs = subtotal_specs(table, table.row_field_order(), depth);
          for (const std::optional<Aggregation>& spec : specs) {
            std::vector<Value> row_values(data_field_count, Value::blank());
            std::vector<std::vector<Value>> col_values(col_leaf_count,
                                                       std::vector<Value>(data_field_count, Value::blank()));
            for (std::size_t df_idx = 0; df_idx < data_field_count; ++df_idx) {
              const Aggregation agg = aggregation_for(spec, table.data_fields()[df_idx]);
              const std::uint32_t field_index = table.data_fields()[df_idx].field_index;
              const MissingStats missing =
                  missing_custom_subtotal_stats(table, depth, spec, table.data_fields()[df_idx].aggregation);
              row_values[df_idx] = aggregate_total_or_blank(both_axes, agg, cache, buckets, all_records, subtotal_rows,
                                                            all_col_leaves, field_index, result, missing);
              for (std::size_t c = 0; c < col_leaf_count; ++c) {
                col_values[c][df_idx] =
                    aggregate_records_or_blank(agg, cache, col_records.views[c], field_index, result);
              }
            }
            RowSubtotal subtotal;
            subtotal.labels = labels;
            subtotal.depth = static_cast<std::uint32_t>(depth);
            subtotal.aggregation = spec;
            subtotal.values = row_values;
            subtotal.col_values = std::move(col_values);
            row_subtotal_leaf_sets.push_back(subtotal_rows);
            result.row_subtotals.push_back(std::move(subtotal));
            subtotals.push_back(std::move(row_values));
          }
        });
  }
}

/// 5b. Column-direction subtotals. The shape mirrors row_subtotals but each
/// subtotal stores one row-leaf x data-field matrix because a rendered
/// subtotal column has one value per row leaf.
void compute_col_subtotals(const PivotTable& table, const PivotCache& cache, const RecordBuckets& buckets,
                           HierNode& col_tree, const std::vector<HierLevel>& col_levels, std::size_t row_leaf_count,
                           const std::vector<std::size_t>& all_row_leaves, bool both_axes, PivotResult& result,
                           std::vector<std::vector<std::size_t>>& col_subtotal_leaf_sets) {
  const std::size_t data_field_count = table.data_fields().size();
  if (!col_levels.empty() && data_field_count > 0) {
    std::vector<std::size_t> stack_col_leaves;

    walk_subtotal_tree(
        col_tree, col_levels, table, stack_col_leaves,
        [&](const std::vector<std::string>& labels, std::size_t depth, std::size_t collected_start,
            const std::vector<std::size_t>& leaves) {
          // Mirror row-axis custom subtotal behavior: each selected
          // function emits a distinct subtotal column. An empty spec
          // retains the data field's own aggregation.
          const std::vector<std::optional<Aggregation>> specs = subtotal_specs(table, table.col_field_order(), depth);
          const std::vector<std::size_t> subtotal_cols(leaves.begin() + static_cast<std::ptrdiff_t>(collected_start),
                                                       leaves.end());
          const LeafRecordViews row_records = per_row_leaf_record_views(buckets, all_row_leaves, subtotal_cols);
          std::vector<RecordIndexSpan> all_spans;
          const RecordIndexView all_records =
              make_leaf_set_record_view(buckets, all_row_leaves, subtotal_cols, all_spans);
          for (const std::optional<Aggregation>& spec : specs) {
            ColSubtotal subtotal;
            subtotal.labels = labels;
            subtotal.depth = static_cast<std::uint32_t>(depth);
            subtotal.aggregation = spec;
            subtotal.values.assign(row_leaf_count, std::vector<Value>(data_field_count, Value::blank()));
            subtotal.total.assign(data_field_count, Value::blank());

            for (std::size_t r = 0; r < row_leaf_count; ++r) {
              for (std::size_t df_idx = 0; df_idx < data_field_count; ++df_idx) {
                const PivotDataField& df = table.data_fields()[df_idx];
                const Aggregation aggregation = aggregation_for(spec, df);
                subtotal.values[r][df_idx] =
                    aggregate_records_or_blank(aggregation, cache, row_records.views[r], df.field_index, result);
              }
            }
            // The subtotal's own total across every row leaf,
            // re-aggregated the same way `RowSubtotal::values`
            // is (never summed from `subtotal.values`, which
            // would be wrong for a non-additive aggregation).
            for (std::size_t df_idx = 0; df_idx < data_field_count; ++df_idx) {
              const PivotDataField& df = table.data_fields()[df_idx];
              const Aggregation aggregation = aggregation_for(spec, df);
              subtotal.total[df_idx] = aggregate_total_or_blank(both_axes, aggregation, cache, buckets, all_records,
                                                                all_row_leaves, subtotal_cols, df.field_index, result);
            }
            col_subtotal_leaf_sets.push_back(subtotal_cols);
            result.col_subtotals.push_back(std::move(subtotal));
          }
        });
  }
}

/// Row-subtotal x column-subtotal intersections.
void compute_subtotal_intersections(const PivotTable& table, const PivotCache& cache, const RecordBuckets& buckets,
                                    PivotResult& result,
                                    const std::vector<std::vector<std::size_t>>& row_subtotal_leaf_sets,
                                    const std::vector<std::vector<std::size_t>>& col_subtotal_leaf_sets) {
  const std::size_t data_field_count = table.data_fields().size();
  if (!result.row_subtotals.empty() && !result.col_subtotals.empty() && data_field_count > 0) {
    for (std::size_t rs = 0; rs < result.row_subtotals.size(); ++rs) {
      RowSubtotal& row_subtotal = result.row_subtotals[rs];
      row_subtotal.col_subtotal_values.assign(result.col_subtotals.size(),
                                              std::vector<Value>(data_field_count, Value::blank()));
      if (rs >= row_subtotal_leaf_sets.size()) {
        continue;
      }
      for (std::size_t cs = 0; cs < result.col_subtotals.size(); ++cs) {
        if (cs >= col_subtotal_leaf_sets.size()) {
          continue;
        }
        for (std::size_t df_idx = 0; df_idx < data_field_count; ++df_idx) {
          const PivotDataField& df = table.data_fields()[df_idx];
          const ColSubtotal& col_subtotal = result.col_subtotals[cs];
          const Aggregation aggregation = aggregation_for(col_subtotal.aggregation, df);
          row_subtotal.col_subtotal_values[cs][df_idx] =
              aggregate_row_partials_or_blank(aggregation, cache, buckets, row_subtotal_leaf_sets[rs],
                                              col_subtotal_leaf_sets[cs], df.field_index, result);
        }
      }
    }
  }
}

/// 6. Grand totals, one slot per data field. The legacy single-value
/// `grand_total` mirrors slot 0 for existing GETPIVOTDATA callers. Computed
/// even with both strips hidden: Percent of Grand Total and Index divide by
/// the whole-table aggregate, which is dropped again after step 8.
void compute_grand_totals(const PivotTable& table, const PivotCache& cache, const RecordBuckets& buckets,
                          const std::vector<std::size_t>& all_row_leaves,
                          const std::vector<std::size_t>& all_col_leaves, bool both_axes, PivotResult& result) {
  const std::size_t data_field_count = table.data_fields().size();
  if (data_field_count > 0) {
    result.grand_totals.reserve(data_field_count);
    // Leaf order, not source order: the SUM snap makes the order observable.
    std::vector<RecordIndexSpan> spans;
    const RecordIndexView records = make_leaf_set_record_view(buckets, all_row_leaves, all_col_leaves, spans);
    for (const PivotDataField& df : table.data_fields()) {
      result.grand_totals.push_back(aggregate_total_or_blank(both_axes, df.aggregation, cache, buckets, records,
                                                             all_row_leaves, all_col_leaves, df.field_index, result));
    }
    sync_grand_total(result);
  }
}

/// Steps 6 (tail) - 8: total recomputation, value-axis filters, calculated
/// fields and show-values-as transforms.
void finish_result(const PivotTable& table, const PivotCache& cache, const CalculatedPlan& plan,
                   const RecordBuckets& buckets, std::size_t row_leaf_count, std::size_t col_leaf_count,
                   bool has_calculated_cells, std::vector<std::vector<std::size_t>>& row_subtotal_leaf_sets,
                   std::vector<std::vector<std::size_t>>& col_subtotal_leaf_sets, PivotResult& result) {
  // Sum totals are running sums of the rendered cells, not of the records.
  recompute_sum_totals_from_cells(table, result, row_subtotal_leaf_sets, col_subtotal_leaf_sets);
  // With calculated items every total folds the cells, the items' included.
  std::vector<bool> item_slots(plan.calculated_slots().size());
  for (std::size_t slot = 0; slot < item_slots.size(); ++slot) {
    item_slots[slot] = !plan.calculated_slots()[slot];
  }
  if (has_calculated_cells) {
    combine_totals_from_cells(table, result, item_slots, row_subtotal_leaf_sets, col_subtotal_leaf_sets);
  }

  // 7. Value-axis filters (Top-N, GreaterThan, Between).
  const bool totals_rebuilt =
      apply_value_filters(table, cache, buckets, row_leaf_count, col_leaf_count, result, row_subtotal_leaf_sets,
                          col_subtotal_leaf_sets, plan, has_calculated_cells);
  if (has_calculated_cells && totals_rebuilt) {
    combine_totals_from_cells(table, result, item_slots, row_subtotal_leaf_sets, col_subtotal_leaf_sets);
  }

  // Calculated fields read the Sums of their fields at every cell and total.
  plan.fill_field_slots(result);

  // 8. Show-values-as transforms.
  apply_show_values_as_transforms(table, cache, result);

  plan.drop_sum_slots(result);
  if (!table.grand_totals_rows() && !table.grand_totals_cols()) {
    result.grand_totals.clear();
    result.grand_total = Value::blank();
  }
}

/// Steps 2-8 on `table`, which is `source` with the plan's hidden Sum data
/// fields appended.
Expected<PivotResult, Error> evaluate_table(const PivotTable& table, const PivotTable& source, const PivotCache& cache,
                                            const PivotLayoutOptions& options, const PivotFilterEnv& env,
                                            const CalculatedPlan& plan) {
  // 2. Filter records.
  //
  // Everything the filter derives from the table alone — which items each
  // field hides, which field an axis filter names, which window a relative
  // period spans — is derived once here rather than per record. That is what
  // keeps the pass linear in the record count instead of scaling with the
  // item lists too, and it is also what makes the clock reading single: an
  // evaluation spanning midnight would otherwise filter its early records
  // against one day and its later ones against the next.
  const PivotFilterEnv resolved_env = pin_filter_env(env);
  const PreparedRecordFilter record_filter(table, cache, resolved_env);
  const std::vector<std::size_t> surviving = surviving_record_indices(cache, record_filter);

  // 3. Build hierarchies.
  LevelBuilder level_builder(table, source, cache, options, env);
  const std::vector<HierLevel> row_levels = build_levels(level_builder, table.row_field_order());
  const std::vector<HierLevel> col_levels = build_levels(level_builder, table.col_field_order());

  HierNode row_tree;
  HierNode col_tree;

  std::vector<HierNode*> row_leaves_for_record(surviving.size(), nullptr);
  std::vector<HierNode*> col_leaves_for_record(surviving.size(), nullptr);
  insert_record_paths(cache, options, resolved_env, surviving, row_levels, col_levels, row_tree, col_tree,
                      row_leaves_for_record, col_leaves_for_record);

  add_recordless_items(table, cache, options, resolved_env, record_filter, surviving, row_tree, row_levels, col_tree,
                       col_levels);
  PivotResult result;
  assign_hierarchy_value_sort_keys(table, cache, plan, row_tree, row_levels, col_tree, col_levels, result);

  std::vector<HierNode*> row_leaves;
  std::vector<HierNode*> col_leaves;
  finalize_axes(table, cache, options, row_tree, row_levels, col_tree, col_levels, row_leaves, col_leaves, result);

  // Degenerate axis: if a side has no field configured, treat it as a
  // single implicit leaf so the values matrix still has a slot per
  // surviving record group on the populated axis.
  const std::size_t row_leaf_count = row_levels.empty() ? 1 : row_leaves.size();
  const std::size_t col_leaf_count = col_levels.empty() ? 1 : col_leaves.size();

  RETURN_IF_ERROR(check_result_cell_budget(row_leaf_count, col_leaf_count));

  const RecordBuckets buckets = bucket_records(row_leaf_count, col_leaf_count, surviving, row_levels, col_levels,
                                               row_leaves_for_record, col_leaves_for_record);

  aggregate_cell_values(table, cache, buckets, row_leaf_count, col_leaf_count, result);
  const bool has_calculated_cells =
      fill_calculated_item_cells(cache, plan, row_tree, row_levels, col_tree, col_levels, result);

  const std::vector<std::size_t> all_row_leaves = identity_indices(row_leaf_count);
  const std::vector<std::size_t> all_col_leaves = identity_indices(col_leaf_count);
  // A total across both axes combines row partials; a one-axis layout chains its records.
  const bool both_axes = !row_levels.empty() && !col_levels.empty();
  compute_leaf_totals(table, cache, buckets, row_leaf_count, col_leaf_count, all_row_leaves, all_col_leaves, result);

  std::vector<std::vector<std::size_t>> row_subtotal_leaf_sets;
  std::vector<std::vector<std::size_t>> col_subtotal_leaf_sets;
  compute_row_subtotals(table, cache, buckets, row_tree, row_levels, col_leaf_count, all_col_leaves, both_axes, result,
                        row_subtotal_leaf_sets);
  compute_col_subtotals(table, cache, buckets, col_tree, col_levels, row_leaf_count, all_row_leaves, both_axes, result,
                        col_subtotal_leaf_sets);
  compute_subtotal_intersections(table, cache, buckets, result, row_subtotal_leaf_sets, col_subtotal_leaf_sets);
  compute_grand_totals(table, cache, buckets, all_row_leaves, all_col_leaves, both_axes, result);

  finish_result(table, cache, plan, buckets, row_leaf_count, col_leaf_count, has_calculated_cells,
                row_subtotal_leaf_sets, col_subtotal_leaf_sets, result);

  return result;
}

}  // namespace

Expected<PivotResult, Error> evaluate(const PivotTable& table, const PivotCache& cache,
                                      const PivotLayoutOptions& options, const PivotFilterEnv& env) {
  // Item identity, ordering and label filters collate under this profile; formulas count text in its unit.
  const eval::ScopedEvalProfile profile_scope(options.profile, options.text_index_unit);
  // 1. Validate.
  if (table.pivot_cache_id() != cache.cache_id()) {
    return make_error(FormulonErrorCode::kEvalPivotMissing, "pivot table cache_id does not match supplied PivotCache",
                      "table=\"" + table.name() + "\" table.cache_id=" + std::to_string(table.pivot_cache_id()) +
                          " cache.cache_id=" + std::to_string(cache.cache_id()));
  }
  for (std::size_t i = 0; i < table.data_fields().size(); ++i) {
    const PivotDataField& df = table.data_fields()[i];
    if (df.field_index >= cache.fields().size()) {
      return make_error(FormulonErrorCode::kEvalPivotInvalid, "data field references out-of-range cache field",
                        "data_field=\"" + df.name + "\" field_index=" + std::to_string(df.field_index) +
                            " cache_fields=" + std::to_string(cache.fields().size()));
    }
  }
  const CalculatedPlan plan(table, cache, env.formulas);
  if (plan.sum_fields().empty()) {
    return evaluate_table(table, table, cache, options, env, plan);
  }
  // Calculated fields read the Sums of their fields from hidden data fields.
  const std::unique_ptr<PivotTable> extended = table.clone();
  for (const std::uint32_t field : plan.sum_fields()) {
    PivotDataField sum;
    sum.field_index = field;
    extended->mutable_data_fields().push_back(std::move(sum));
  }
  return evaluate_table(*extended, table, cache, options, env, plan);
}

std::optional<std::uint16_t> parse_num_fmt_id(std::string_view text) {
  if (text.empty() || text.size() > 5U) {
    return std::nullopt;
  }
  std::uint32_t id = 0;
  for (const char c : text) {
    if (c < '0' || c > '9') {
      return std::nullopt;
    }
    id = id * 10U + static_cast<std::uint32_t>(c - '0');
  }
  return id > kMaxNumFmtId ? std::nullopt : std::optional<std::uint16_t>(static_cast<std::uint16_t>(id));
}

std::optional<std::uint16_t> ItemNumFmt::for_item(double item) const {
  return time_id.has_value() ? std::optional<std::uint16_t>(date_item_num_fmt_id(date_item_parts(item), *time_id)) : id;
}

ItemNumFmt item_num_fmt(const PivotTable& table, const PivotCache& cache, std::size_t field_index,
                        const StylesTable* styles, ExcelProfile profile) {
  if (field_index < table.fields().size()) {
    if (const std::optional<std::uint16_t> id = parse_num_fmt_id(table.fields()[field_index].number_format)) {
      return ItemNumFmt{*id != 0U ? id : std::nullopt, std::nullopt};
    }
  }
  if (field_index >= cache.fields().size()) {
    return {};
  }
  // A field holding a date item shows it by its parts whatever the field's format.
  const ItemNumFmt by_parts{std::nullopt, time_item_num_fmt_id(profile)};
  const ItemNumFmt unformatted = field_holds_dates(cache, field_index) ? by_parts : ItemNumFmt{};
  const std::optional<std::uint32_t>& cached = cache.fields()[field_index].num_fmt_id;
  if (!cached.has_value() || *cached == 0U || *cached > kMaxNumFmtId) {
    return unformatted;
  }
  const auto id = static_cast<std::uint16_t>(*cached);
  const std::optional<std::string_view> code =
      styles != nullptr ? effective_num_fmt(*styles, id, profile)
                        : std::optional<std::string_view>(localized_builtin_num_fmt(id, profile));
  // The source cells' format labels date and time items only; a number item shows General.
  if (!code.has_value() || !text_format::shows_date_or_time(*code, text_format::FormatDialect::kStored)) {
    return unformatted;
  }
  // A date or time item is shown by its parts, whatever the code.
  return ItemNumFmt{id, time_item_num_fmt_id(profile)};
}

ItemNumFmt item_num_fmt(const PivotTable& table, const PivotCache& cache, std::string_view field_name,
                        const StylesTable* styles, ExcelProfile profile) {
  for (std::size_t i = 0; i < table.fields().size(); ++i) {
    if (pivot_field_display_name(table.fields()[i]) == field_name) {
      return item_num_fmt(table, cache, i, styles, profile);
    }
  }
  return {};
}

}  // namespace formulon::pivot
