
#include "pivot/hierarchy_builder.h"

#include <algorithm>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "eval/text_format/display_text.h"
#include "pivot/field_grouping.h"
#include "pivot/item_value_order.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_index.h"
#include "pivot/pivot_result.h"
#include "pivot/pivot_types.h"
#include "pivot/record_access.h"
#include "pivot/value_order.h"
#include "utils/checked_index.h"
#include "utils/index_sort.h"
#include "value.h"

namespace formulon::pivot {
namespace {

/// Removes the leaves of `node`'s subtree whose position in `keep` is
/// false and any interior node left empty. `leaf_cursor` advances once per
/// visited leaf. Returns true iff `node` or any descendant survives.
bool prune_node(AxisHierarchyNode& node, const std::vector<bool>& keep, std::size_t& leaf_cursor) {
  if (node.children.empty()) {
    const bool survives = (leaf_cursor < keep.size()) ? keep[leaf_cursor] : true;
    ++leaf_cursor;
    return survives;
  }
  std::vector<AxisHierarchyNode> kept;
  kept.reserve(node.children.size());
  for (auto& child : node.children) {
    if (prune_node(child, keep, leaf_cursor)) {
      kept.push_back(std::move(child));
    }
  }
  node.children = std::move(kept);
  return !node.children.empty();
}

void collect_axis_leaf_groups(const AxisHierarchyNode& node, std::size_t depth, std::size_t target_depth,
                              std::size_t parent, std::size_t& next_parent, std::size_t& leaf_cursor,
                              std::vector<AxisLeafGroup>& out) {
  if (depth == target_depth || node.children.empty()) {
    const std::size_t count = count_node_leaves(node);
    out.push_back({leaf_cursor, count, parent});
    leaf_cursor += count;
    return;
  }
  const std::size_t child_parent = depth + 1U == target_depth ? next_parent++ : parent;
  for (const auto& child : node.children) {
    collect_axis_leaf_groups(child, depth + 1U, target_depth, child_parent, next_parent, leaf_cursor, out);
  }
}

/// Whether the number item `key` draws General: a number that is not a date in a field holding dates.
bool draws_general(const HierLevel& level, const ItemIdentity& key) {
  return level.numbers_draw_general && key.value.is_number() && !key.is_date;
}

/// The index into `part_number_formats` `level` shows the number item `key` by; nullopt when it shows it otherwise.
std::optional<std::size_t> item_parts_slot(const HierLevel& level, const ItemIdentity& key) {
  if (!level.time_item_num_fmt_id.has_value() || !key.value.is_number() || draws_general(level, key)) {
    return std::nullopt;
  }
  return static_cast<std::size_t>(date_item_parts(key.value.as_number()));
}

/// The label a node keyed `key` on `level` draws for a group item, a blank
/// source cell or a number format; empty when it draws the value's own text.
std::string derived_label_for(const HierLevel& level, const ItemIdentity& key, std::string_view blank_item_label,
                              bool date1904, ExcelProfile profile) {
  const Value& raw = key.value;
  if (level.group_items != nullptr && raw.is_number()) {
    const std::optional<std::size_t> item = index_from_double(raw.as_number(), level.group_items->size());
    return item.has_value() ? display_string((*level.group_items)[*item]) : std::string();
  }
  if (raw.is_blank()) {
    // A source cell with no value still occupies a group on the axis, so
    // the group needs a name: the label is what the grid draws, and it is
    // the only literal GETPIVOTDATA can address the group by, since that
    // lookup matches labels exactly. The placeholder text itself belongs
    // to the locale and arrives from the caller.
    return std::string(blank_item_label);
  }
  if (draws_general(level, key)) {
    return {};
  }
  if (const std::optional<std::size_t> slot = item_parts_slot(level, key)) {
    const std::uint16_t id = date_item_num_fmt_id(static_cast<DateItemParts>(*slot), *level.time_item_num_fmt_id);
    return text_format::format_value_for_builtin_id(raw, id, date1904, profile).text;
  }
  if (!level.number_format.empty() && raw.is_number()) {
    return (level.number_format_builtin_id
                ? text_format::format_value_for_builtin_id(raw, *level.number_format_builtin_id, date1904, profile)
                : text_format::format_value_for_display(raw, level.number_format, date1904, profile))
        .text;
  }
  return {};
}

/// The label a node keyed `key` on `level` draws instead of its cache value's
/// text; nullopt when it draws that text. A caption overrides even when empty.
std::optional<std::string> label_override_for(const HierLevel& level, const ItemIdentity& key,
                                              std::string_view blank_item_label, bool date1904, ExcelProfile profile) {
  if (level.captions != nullptr) {
    if (const auto it_caption = level.captions->find(key); it_caption != level.captions->end()) {
      return it_caption->second;
    }
  }
  std::string derived = derived_label_for(level, key, blank_item_label, date1904, profile);
  if (derived.empty()) {
    return std::nullopt;
  }
  return derived;
}

/// Copies the subtree shape of `src` (keys, labels, calculated flags) into `dst`.
void merge_shape(HierNode& dst, const HierNode& src) {
  for (const auto& [key, child] : src.children) {
    auto [it, inserted] = dst.children.try_emplace(key);
    if (inserted) {
      it->second.label_override = child.label_override;
      it->second.calculated = child.calculated;
    }
    merge_shape(it->second, child);
  }
}

/// Whether `fill` lists the items of every level from `depth` down.
bool fill_lists_levels(const ShowAllFill& fill, std::size_t depth, std::size_t level_count) {
  for (std::size_t d = depth; d < level_count; ++d) {
    if (d >= fill.size() || !fill[d].has_value()) {
      return false;
    }
  }
  return true;
}

/// Adds every `fill` item of level `depth` under `node`, and below each of them every item of the deeper levels.
void add_fill_at(HierNode& node, const std::vector<HierLevel>& levels, const ShowAllFill& fill, std::size_t depth,
                 std::string_view blank_item_label, bool date1904, ExcelProfile profile) {
  for (const RecordlessItem& item : *fill[depth]) {
    auto [it, inserted] = node.children.try_emplace(item.key);
    if (inserted) {
      it->second.label_override = label_override_for(levels[depth], item.key, blank_item_label, date1904, profile);
      it->second.calculated = item.calculated;
    }
    if (depth + 1U < levels.size()) {
      add_fill_at(it->second, levels, fill, depth + 1U, blank_item_label, date1904, profile);
    }
  }
}

void add_recordless_at(HierNode& node, const std::vector<HierLevel>& levels,
                       const std::vector<std::vector<RecordlessItem>>& items, const ShowAllFill& fill,
                       std::size_t depth, std::string_view blank_item_label, bool date1904, ExcelProfile profile) {
  if (depth >= levels.size()) {
    return;
  }
  if (depth < items.size()) {
    std::vector<const HierNode*> real_children;
    for (const auto& entry : node.children) {
      if (!entry.second.calculated) {
        real_children.push_back(&entry.second);
      }
    }
    for (const RecordlessItem& item : items[depth]) {
      auto [it, inserted] = node.children.try_emplace(item.key);
      if (!inserted) {
        continue;
      }
      it->second.label_override = label_override_for(levels[depth], item.key, blank_item_label, date1904, profile);
      it->second.calculated = item.calculated;
      if (depth + 1U >= levels.size()) {
        continue;
      }
      // A `showAll` item without records lists every inner item; a calculated one takes its siblings' inner items.
      if (!item.calculated && fill_lists_levels(fill, depth + 1U, levels.size())) {
        add_fill_at(it->second, levels, fill, depth + 1U, blank_item_label, date1904, profile);
        continue;
      }
      for (const HierNode* sibling : real_children) {
        merge_shape(it->second, *sibling);
      }
    }
  }
  for (auto& entry : node.children) {
    add_recordless_at(entry.second, levels, items, fill, depth + 1U, blank_item_label, date1904, profile);
  }
}

void collect_paths_at(HierNode& node, const std::vector<HierLevel>& levels, std::size_t depth,
                      std::vector<LeafPathStep>& path, AxisLeafPaths& out) {
  const std::vector<OrderedHierarchyChild> entries = ordered_children(node, levels, depth);
  const std::size_t siblings = out.sibling_keys.size();
  out.sibling_keys.emplace_back();
  for (const OrderedHierarchyChild& entry : entries) {
    out.sibling_keys[siblings].push_back(*entry.key);
  }
  for (const OrderedHierarchyChild& entry : entries) {
    path.push_back(LeafPathStep{depth < levels.size() ? levels[depth].field_index : 0U, *entry.key, siblings});
    if (entry.node->children.empty()) {
      if (entry.node->leaf_index >= out.paths.size()) {
        out.paths.resize(entry.node->leaf_index + 1U);
      }
      out.paths[entry.node->leaf_index] = path;
    } else {
      collect_paths_at(*entry.node, levels, depth + 1U, path, out);
    }
    path.pop_back();
  }
}

}  // namespace

DateItemParts date_item_parts(double item) {
  const double days = std::floor(item);
  if (days == 0.0) {
    return DateItemParts::kTime;
  }
  return item == days ? DateItemParts::kDays : DateItemParts::kBoth;
}

std::uint16_t date_item_num_fmt_id(DateItemParts parts, std::uint16_t time_id) {
  switch (parts) {
    case DateItemParts::kDays:
      return kShortDateNumFmtId;
    case DateItemParts::kTime:
      return time_id;
    case DateItemParts::kBoth:
      break;
  }
  return kDateTimeNumFmtId;
}

std::size_t count_node_leaves(const AxisHierarchyNode& node) {
  if (node.children.empty()) {
    return 1;
  }
  std::size_t n = 0;
  for (const AxisHierarchyNode& child : node.children) {
    n += count_node_leaves(child);
  }
  return n;
}

HierNode* insert_path(const PivotCache& cache, const std::vector<HierLevel>& levels, const PivotCacheRecord& record,
                      std::size_t record_index, HierNode& root, std::string_view blank_item_label, bool date1904,
                      ExcelProfile profile) {
  HierNode* cursor = &root;
  for (const HierLevel& level : levels) {
    const std::optional<std::size_t> item = shared_item_index(cache, record, level.field_index);
    std::vector<std::pair<std::size_t, HierNode*>>& memo = cursor->shared_item_children;
    auto slot = memo.end();
    if (item.has_value()) {
      slot = std::lower_bound(
          memo.begin(), memo.end(), *item,
          [](const std::pair<std::size_t, HierNode*>& entry, std::size_t key) { return entry.first < key; });
    }
    HierNode* child = nullptr;
    if (item.has_value() && slot != memo.end() && slot->first == *item) {
      child = slot->second;
    } else {
      // Inline values and shared items that collate equal meet here, in one node.
      const ItemIdentity key = axis_cell_identity(cache, record, level.field_index, date1904);
      auto [it, inserted] = cursor->children.try_emplace(key);
      if (inserted) {
        it->second.label_override = label_override_for(level, key, blank_item_label, date1904, profile);
        it->second.picture = cell_picture(cache, record, level.field_index);
      }
      child = &it->second;
      if (item.has_value()) {
        memo.insert(slot, {*item, child});
      }
    }
    cursor = child;
    cursor->first_record = std::min(cursor->first_record, record_index);
    // Only value-sorted levels consume record indices.
    if (level.value_sort_slot.has_value()) {
      cursor->record_indices.push_back(record_index);
    }
  }
  return cursor;
}

void add_recordless_nodes(HierNode& tree, const std::vector<HierLevel>& levels,
                          const std::vector<std::vector<RecordlessItem>>& items, const ShowAllFill& fill,
                          std::string_view blank_item_label, bool date1904, ExcelProfile profile) {
  add_recordless_at(tree, levels, items, fill, 0U, blank_item_label, date1904, profile);
}

AxisLeafPaths collect_leaf_paths(HierNode& tree, const std::vector<HierLevel>& levels) {
  AxisLeafPaths out;
  if (levels.empty()) {
    out.paths.emplace_back();
    return out;
  }
  std::vector<LeafPathStep> path;
  collect_paths_at(tree, levels, 0U, path, out);
  return out;
}

std::string node_label(const HierarchyKey& key, const HierNode& child) {
  if (child.label_override.has_value()) {
    return *child.label_override;
  }
  return display_string(key.value);
}

void finalize_hierarchy(HierNode& tree, const std::vector<HierLevel>& levels, std::size_t depth,
                        std::vector<AxisHierarchyNode>& out, std::vector<HierNode*>& leaves,
                        std::deque<std::string>& text_storage) {
  if (tree.children.empty()) {
    return;
  }
  out.reserve(tree.children.size());
  const std::vector<OrderedHierarchyChild> entries = ordered_children(tree, levels, depth);
  const auto append = [&](const HierarchyKey& key, HierNode& child) {
    AxisHierarchyNode node;
    node.label = node_label(key, child);
    if (child.picture.is_picture()) {
      node.picture = child.picture;
    }
    if (key.value.is_text()) {
      node.identity = intern_text(text_storage, key.value.as_text());
    } else {
      node.identity = key.value;
    }
    node.identity_is_date = key.is_date;
    if (depth < levels.size()) {
      const HierLevel& level = levels[depth];
      node.identity_is_group_item = level.group_items != nullptr;
      if (level.show_detail != nullptr) {
        if (const auto it = level.show_detail->find(key); it != level.show_detail->end()) {
          node.show_detail = it->second;
        }
      }
      const bool captioned = level.captions != nullptr && level.captions->count(key) != 0U;
      if (key.value.is_number() && !captioned && !draws_general(level, key)) {
        const std::optional<std::size_t> slot = item_parts_slot(level, key);
        node.number_format = slot.has_value() ? level.part_number_formats[*slot] : level.number_format;
      }
    }
    if (child.children.empty()) {
      child.leaf_index = leaves.size();
      leaves.push_back(&child);
    } else {
      finalize_hierarchy(child, levels, depth + 1U, node.children, leaves, text_storage);
    }
    out.push_back(std::move(node));
  };
  for (const OrderedHierarchyChild& entry : entries) {
    append(*entry.key, *entry.node);
  }
}

void prune_top_level(std::vector<AxisHierarchyNode>& roots, const std::vector<bool>& keep) {
  std::size_t cursor = 0;
  std::vector<AxisHierarchyNode> kept;
  kept.reserve(roots.size());
  for (auto& root : roots) {
    if (prune_node(root, keep, cursor)) {
      kept.push_back(std::move(root));
    }
  }
  roots = std::move(kept);
}

std::vector<AxisLeafGroup> axis_leaf_groups_at_depth(const std::vector<AxisHierarchyNode>& roots,
                                                     std::size_t target_depth) {
  std::vector<AxisLeafGroup> groups;
  std::size_t next_parent = target_depth == 0 ? 1U : 0U;
  std::size_t leaf_cursor = 0;
  for (const auto& root : roots) {
    collect_axis_leaf_groups(root, 0, target_depth, 0, next_parent, leaf_cursor, groups);
  }
  return groups;
}

void ManualOrder::add(const ItemIdentity& identity, std::size_t position) {
  entries_.push_back(entry_for(identity, position));
}

void ManualOrder::finish() {
  // Stable, so the first enumerated of the values one value matches leads its run and is the one kept.
  sort_by_index(entries_, less);
  std::size_t kept = 0;
  for (std::size_t i = 0; i < entries_.size(); ++i) {
    if (kept != 0 && !less(entries_[kept - 1U], entries_[i])) {
      continue;
    }
    if (kept != i) {
      entries_[kept] = std::move(entries_[i]);
    }
    ++kept;
  }
  entries_.erase(entries_.begin() + static_cast<std::ptrdiff_t>(kept), entries_.end());
}

void order_by_value(std::vector<OrderedHierarchyChild>& entries, const ManualOrder* item_list, bool ascending) {
  if (entries.size() < 2U) {
    return;
  }
  constexpr std::size_t kUnlisted = static_cast<std::size_t>(-1);
  std::vector<std::size_t> listed;
  listed.reserve(entries.size());
  for (const OrderedHierarchyChild& entry : entries) {
    listed.push_back(item_list != nullptr ? item_list->find(*entry.key).value_or(kUnlisted) : kUnlisted);
  }
  std::vector<std::uint32_t> order;
  sorted_index_order_ascending(order, listed);
  apply_index_order(entries, order);

  const auto value_of = [&entries](std::uint32_t at) {
    return entries[at].node->value_sort_key.value_or(Value::number(0.0));
  };
  const auto less = [&value_of](std::uint32_t lhs, std::uint32_t rhs) {
    return value_less(value_of(lhs), value_of(rhs));
  };
  sorted_index_order(order, static_cast<std::uint32_t>(entries.size()), make_index_less(less));
  std::vector<std::uint32_t> ranks(entries.size());
  std::uint32_t rank = 0;
  for (std::size_t i = 0; i < order.size(); ++i) {
    rank += i != 0U && less(order[i - 1U], order[i]) ? 1U : 0U;
    ranks[order[i]] = rank;
  }
  apply_index_order(entries, value_sort_order(ranks, ascending));
}

std::optional<std::size_t> ManualOrder::find(const ItemIdentity& identity) const {
  const Entry probe = entry_for(identity, 0);
  const auto it = std::lower_bound(entries_.begin(), entries_.end(), probe, less);
  if (it == entries_.end() || less(probe, *it)) {
    return std::nullopt;
  }
  return it->position;
}

ManualOrder::Entry ManualOrder::entry_for(const ItemIdentity& identity, std::size_t position) {
  const Value& value = identity.value;
  std::string key = value.is_text() ? text_order_key(value.as_text()) : std::string();
  return Entry{identity, std::move(key), position};
}

bool ManualOrder::less(const Entry& lhs, const Entry& rhs) {
  if (lhs.identity.value.is_text() && rhs.identity.value.is_text()) {
    return text_order_key_less(lhs.text_key, rhs.text_key);
  }
  return identity_less(lhs.identity, rhs.identity);
}

void walk_subtotal_tree(HierNode& tree, const std::vector<HierLevel>& levels, const PivotTable& table,
                        std::vector<std::size_t>& stack_leaves, SubtotalVisit visit, void* ctx) {
  auto field_at_depth = [&](std::size_t depth) -> const PivotField* {
    if (depth >= levels.size()) {
      return nullptr;
    }
    const std::uint32_t fi = levels[depth].field_index;
    if (fi >= table.fields().size()) {
      return nullptr;
    }
    return &table.fields()[fi];
  };

  struct Frame {
    HierNode* node;
    std::vector<OrderedHierarchyChild> children;
    std::size_t child_cursor;
    std::size_t depth;
    std::size_t collected_start;
  };

  // Label path of the frame on top; entry `i` is the label at depth `i + 1`.
  std::vector<std::string> path;
  std::vector<Frame> stack;
  stack.push_back({&tree, ordered_children(tree, levels, 0), 0, 0, 0});

  while (!stack.empty()) {
    Frame& top = stack.back();
    if (top.child_cursor == top.children.size()) {
      if (top.depth > 0 && !top.node->children.empty()) {
        const PivotField* field = field_at_depth(top.depth - 1);
        if (field != nullptr && shows_subtotals(*field)) {
          path.resize(top.depth);
          visit(ctx, path, top.depth - 1, top.collected_start, stack_leaves);
        }
      }
      stack.pop_back();
      continue;
    }
    const OrderedHierarchyChild& entry = top.children[top.child_cursor++];
    HierNode* child = entry.node;
    if (child->children.empty()) {
      stack_leaves.push_back(child->leaf_index);
    } else {
      path.resize(top.depth);
      path.push_back(node_label(*entry.key, *child));
      stack.push_back(
          {child, ordered_children(*child, levels, top.depth + 1U), 0, top.depth + 1U, stack_leaves.size()});
    }
  }
}

}  // namespace formulon::pivot
