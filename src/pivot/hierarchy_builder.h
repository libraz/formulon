//
// Hierarchy construction for the pivot evaluator.
//
// The hierarchy is built as a nested `std::map<HierarchyKey, HierNode,
// HierarchyKeyLess>` so the ordering emerges naturally from `HierarchyKeyLess`.
// After every record is inserted, `finalize_hierarchy` flattens the tree into
// the public `AxisHierarchyNode` shape and remembers the leaf path that each
// surviving record lands on so the per-leaf aggregation pass can reuse the
// work without rewalking the tree.
//
// A node's label can differ from its cache value: `insert_path` stashes an
// item caption, a group field's group item text, or a numeric item rendered
// in its field's number format on the inserted child. The node's key, and so
// its order and identity, stays the cache value, with a date told apart from
// a number of the same serial (`ItemIdentity`).

#ifndef FORMULON_PIVOT_HIERARCHY_BUILDER_H_
#define FORMULON_PIVOT_HIERARCHY_BUILDER_H_

#include <algorithm>
#include <array>
#include <cstddef>
#include <cstdint>
#include <deque>
#include <map>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "excel_profile.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_result.h"
#include "pivot/pivot_table.h"
#include "pivot/pivot_types.h"
#include "pivot/value_order.h"
#include "utils/index_sort.h"
#include "value.h"

namespace formulon::pivot {

using HierarchyKey = ItemIdentity;
using HierarchyKeyLess = ItemIdentityLess;

/// The document position of each item a manually sorted field's `<items>` enumerates, matched and ordered as
/// `ItemIdentityLess` matches and orders: text by `text_order_key`, so each text is collated once rather than once per
/// comparison; every other kind by `identity_less`. Of the items one identity matches, the first enumerated keeps its
/// position. Built and read inside `pivot::evaluate`'s profile scope.
class ManualOrder {
 public:
  /// Adds `identity` at `position`; positions arrive ascending.
  void add(const ItemIdentity& identity, std::size_t position);
  /// Orders the added identities; call once, after the last `add` and before any `find`.
  void finish();
  /// The position of the item `identity` matches, if any.
  std::optional<std::size_t> find(const ItemIdentity& identity) const;

 private:
  struct Entry {
    ItemIdentity identity;
    std::string text_key;
    std::size_t position;
  };
  static Entry entry_for(const ItemIdentity& identity, std::size_t position);
  static bool less(const Entry& lhs, const Entry& rhs);

  std::vector<Entry> entries_;
};

struct HierNode {
  std::map<HierarchyKey, HierNode, HierarchyKeyLess> children;
  /// The child each shared-item position already landed on, sorted by position: `insert_path` collates a
  /// position into `children` once and finds it here afterwards.
  std::vector<std::pair<std::size_t, HierNode*>> shared_item_children;
  /// Cache-record indices below this node when its level sorts by a value
  /// field. Ordinary label, descending, and manual-sorted levels leave this
  /// empty because no consumer needs to reconstruct their record set.
  std::vector<std::size_t> record_indices;
  /// Lowest cache-record index below this node; orders manual-sort siblings
  /// that the field's `<items>` never enumerated.
  std::size_t first_record = static_cast<std::size_t>(-1);
  /// Aggregate used when the owning field has SortSpec::by_field. Absent
  /// means normal label ordering remains in effect.
  std::optional<Value> value_sort_key;
  /// Index into the flat leaf array assigned during finalisation. Leaves only.
  std::size_t leaf_index = static_cast<std::size_t>(-1);
  /// When set (an empty string included), used in place of
  /// `display_string(key)` for this node's label. Set by `insert_path` when
  /// the label differs from the cache value's textual form.
  std::optional<std::string> label_override;
  /// True for a calculated item's node, which no record lands on.
  bool calculated = false;
  /// The source picture of a picture item; blank otherwise.
  Value picture = Value::blank();
};

/// Built-in short date and date with time, which a date or time item with whole days is shown in.
inline constexpr std::uint16_t kShortDateNumFmtId = 14U;
inline constexpr std::uint16_t kDateTimeNumFmtId = 22U;

/// The parts a date or time item holds: whole days only, a time of day only (zero included), or both.
enum class DateItemParts : std::uint8_t { kDays, kTime, kBoth };

DateItemParts date_item_parts(double item);

/// The built-in id an item holding `parts` is shown in: short date, `time_id`, or date with time.
std::uint16_t date_item_num_fmt_id(DateItemParts parts, std::uint16_t time_id);

struct HierLevel {
  std::uint32_t field_index;  ///< Index into `PivotTable::fields()`.
  bool ascending;             ///< False reverses this field's item order.
  /// Data-field slot whose value orders this field's items; unset orders them by label.
  std::optional<std::size_t> value_sort_slot;
  /// Non-null when this field's `SortSpec::manual` is set: maps each
  /// `<items>`-enumerated cache value to its document position, so
  /// `ordered_children` can sort siblings by authored order instead of
  /// by label. A value the map does not contain (the cache carries data
  /// `<items>` never enumerated) sorts after every mapped value, in the
  /// source first-appearance order.
  const ManualOrder* manual_order;
  /// Non-null for a grouped field: its `<groupItems>`, which label the
  /// group-item numbers `axis_cell_value` reads from the records.
  const std::vector<Value>* group_items = nullptr;
  /// Non-null when items of this field carry captions: the caption that
  /// replaces the label of each item.
  const std::map<ItemIdentity, std::string, ItemIdentityLess>* captions = nullptr;
  /// Non-null when an item or the default marker of this field is
  /// collapsed: each listed item's `show_detail`, by its identity.
  const std::map<ItemIdentity, bool, ItemIdentityLess>* show_detail = nullptr;
  /// Number-format code a numeric item's label is rendered with; empty
  /// renders General.
  std::string number_format{};
  /// The built-in id whose own code `number_format` is; unset for a record of the book's own.
  std::optional<std::uint16_t> number_format_builtin_id{};
  /// Set on a date or time field, whose numeric items are shown by their parts instead of in `number_format`:
  /// the id a time-only item takes (`date_item_num_fmt_id`).
  std::optional<std::uint16_t> time_item_num_fmt_id{};
  /// The codes, in the profile's locale, of the ids an item is shown in by its parts, by `DateItemParts`.
  std::array<std::string, 3> part_number_formats{};
  /// True when the field holds date items: its number items that are not dates draw General.
  bool numbers_draw_general = false;
};

struct OrderedHierarchyChild {
  const HierarchyKey* key;
  HierNode* node;
  /// The child's authored position when its level sorts manually and `<items>` enumerates its value.
  std::optional<std::size_t> manual_position;
};

/// Returns children in the same display order used by both hierarchy
/// finalisation and subtotal emission. Keeping this comparator in one place
/// is important: the raw map order is not necessarily the rendered order
/// when a field is descending or sorted by a value field.
inline std::vector<OrderedHierarchyChild> ordered_children(HierNode& tree, const std::vector<HierLevel>& levels,
                                                           std::size_t depth) {
  std::vector<OrderedHierarchyChild> entries;
  entries.reserve(tree.children.size());
  for (auto& [key, child] : tree.children) {
    entries.push_back({&key, &child, std::nullopt});
  }
  const bool ascending = depth >= levels.size() || levels[depth].ascending;
  const bool sort_by_value = depth < levels.size() && levels[depth].value_sort_slot.has_value();
  const ManualOrder* manual_order = depth < levels.size() ? levels[depth].manual_order : nullptr;

  // Map order is HierarchyKeyLess with unique keys, so descending is its reverse.
  if (manual_order == nullptr && !sort_by_value) {
    if (!ascending) {
      std::reverse(entries.begin(), entries.end());
    }
    return entries;
  }

  if (manual_order != nullptr) {
    for (OrderedHierarchyChild& entry : entries) {
      entry.manual_position = manual_order->find(*entry.key);
    }
  }
  sort_by_index(entries, [&](const OrderedHierarchyChild& lhs, const OrderedHierarchyChild& rhs) {
    if (manual_order != nullptr) {
      const bool l_mapped = lhs.manual_position.has_value();
      const bool r_mapped = rhs.manual_position.has_value();
      if (l_mapped && r_mapped) {
        if (*lhs.manual_position != *rhs.manual_position) {
          return *lhs.manual_position < *rhs.manual_position;
        }
        // Equal authored position (a malformed file): fall through to
        // label order below.
      } else if (l_mapped != r_mapped) {
        return l_mapped;  // Authored items sort before ones the file never enumerated.
      } else if (lhs.node->first_record != rhs.node->first_record) {
        return lhs.node->first_record < rhs.node->first_record;
      }
    }
    if (sort_by_value && lhs.node->value_sort_key.has_value() && rhs.node->value_sort_key.has_value()) {
      const ValueLess less;
      if (less(*lhs.node->value_sort_key, *rhs.node->value_sort_key)) {
        return ascending;
      }
      if (less(*rhs.node->value_sort_key, *lhs.node->value_sort_key)) {
        return !ascending;
      }
    }
    const HierarchyKeyLess less;
    return ascending ? less(*lhs.key, *rhs.key) : less(*rhs.key, *lhs.key);
  });
  return entries;
}

/// Inserts `record` into `tree`, walking `levels`. Returns the leaf
/// `HierNode*`. The caller assigns leaf indices in a second pass. A blank
/// cache value takes `blank_item_label` (the locale's placeholder) as its
/// label, so no axis node is left unnamed. A caption wins over every other label; a
/// group field's node takes its group item's text, and a numeric node of a
/// level with a `number_format` is rendered in it under `date1904` and
/// `profile`.
HierNode* insert_path(const PivotCache& cache, const std::vector<HierLevel>& levels, const PivotCacheRecord& record,
                      std::size_t record_index, HierNode& root, std::string_view blank_item_label,
                      bool date1904 = false, ExcelProfile profile = default_excel_profile());

/// An item drawn on the axis whether or not a record carries it: a calculated
/// item, or an item of a `showAll` field.
struct RecordlessItem {
  ItemIdentity key;
  bool calculated = false;
};

/// The items a `showAll` item without records draws below it, per level: every
/// item of that level's field that is neither hidden nor missing (missing ones
/// too when the field lists items without data); nullopt where the level's
/// items cannot be listed so (a grouped field, or one whose cache holds no
/// shared items).
using ShowAllFill = std::vector<std::optional<std::vector<RecordlessItem>>>;

/// Adds, under every node whose children sit on level d, a childless node for
/// each `items[d]` entry the node lacks. A `showAll` item above the innermost
/// level takes every `fill` item on each level below it; a calculated item, or
/// a `showAll` item over a level `fill` cannot list, takes the union of its
/// real siblings' subtrees, so its cells line up with theirs. Labels follow
/// `insert_path`.
void add_recordless_nodes(HierNode& tree, const std::vector<HierLevel>& levels,
                          const std::vector<std::vector<RecordlessItem>>& items, const ShowAllFill& fill,
                          std::string_view blank_item_label, bool date1904 = false,
                          ExcelProfile profile = default_excel_profile());

/// One level of a leaf's path.
struct LeafPathStep {
  std::uint32_t field_index = 0;
  ItemIdentity key;
  /// Index into `AxisLeafPaths::sibling_keys`: the node's siblings in display order.
  std::size_t siblings = 0;
};

/// The root-to-leaf path of every leaf of one axis, by leaf index.
struct AxisLeafPaths {
  std::vector<std::vector<ItemIdentity>> sibling_keys;
  std::vector<std::vector<LeafPathStep>> paths;
};

/// Collects the leaf paths of a finalised hierarchy. An axis without levels
/// has one leaf with an empty path.
AxisLeafPaths collect_leaf_paths(HierNode& tree, const std::vector<HierLevel>& levels);

/// Returns the display label for `(key, child)`: the override if set,
/// otherwise the standard `display_string(key.value)`. Used by all hierarchy
/// flatten / subtotal-walk sites.
std::string node_label(const HierarchyKey& key, const HierNode& child);

/// Recursively flattens a hierarchy into `AxisHierarchyNode` form. On the
/// way, assigns each leaf a dense index and pushes the corresponding
/// `HierNode*` into `leaves` so a second pass can attach record indices.
/// Text identities are copied into `text_storage`, whose lifetime is the
/// resulting `PivotResult`.
void finalize_hierarchy(HierNode& tree, const std::vector<HierLevel>& levels, std::size_t depth,
                        std::vector<AxisHierarchyNode>& out, std::vector<HierNode*>& leaves,
                        std::deque<std::string>& text_storage);

/// Removes the leaves at DFS pre-order positions where `keep[i]` is false,
/// then drops any node whose subtree becomes empty, including roots. One
/// leaf cursor is threaded through every root so `keep` lines up with the
/// leaf enumeration `finalize_hierarchy` produced.
void prune_top_level(std::vector<AxisHierarchyNode>& roots, const std::vector<bool>& keep);

/// One axis node at a chosen depth, as the contiguous run of DFS pre-order
/// leaves beneath it. `parent` numbers the node's depth-minus-one ancestor;
/// every group of a depth-0 query shares parent 0.
struct AxisLeafGroup {
  std::size_t first_leaf = 0;
  std::size_t leaf_count = 0;
  std::size_t parent = 0;
};

/// The leaves under `node`; a node with no children is one leaf.
std::size_t count_node_leaves(const AxisHierarchyNode& node);

/// Partitions the (possibly already pruned) axis tree `roots` into its
/// nodes at `target_depth`, in document order. Grouping is structural: it
/// does not depend on whether any field displays subtotals.
std::vector<AxisLeafGroup> axis_leaf_groups_at_depth(const std::vector<AxisHierarchyNode>& roots,
                                                     std::size_t target_depth);

/// Walks `tree` in display order. At every non-leaf level whose
/// `PivotField` `shows_subtotals`, calls
/// `emit_subtotal(labels, depth, collected_start, stack_leaves)` after
/// all descendant leaves have been pushed onto `stack_leaves`.
///
/// `labels` is the label path from root to the subtotal owner; `depth`
/// is the field-order depth of the owner; `collected_start` is the
/// index into `stack_leaves` where this owner's descendants begin
/// (so `[collected_start, stack_leaves.size())` is its leaf set).
template <class EmitSubtotal>
void walk_subtotal_tree(HierNode& tree, const std::vector<HierLevel>& levels, const PivotTable& table,
                        std::vector<std::size_t>& stack_leaves, EmitSubtotal&& emit_subtotal) {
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
          emit_subtotal(path, top.depth - 1, top.collected_start, stack_leaves);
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

#endif  // FORMULON_PIVOT_HIERARCHY_BUILDER_H_
