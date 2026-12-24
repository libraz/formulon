//
// Implementation of the GETPIVOTDATA lazy form. See
// eval/getpivotdata_lazy.h for the public contract.
//
// Algorithm:
//   1. Validate arity (>= 2 and (count - 2) is even).
//   2. Evaluate arg 0 (data field name) eagerly and coerce to text.
//      Errors propagate; a non-coercible value (e.g. an array) surfaces
//      `#REF!`.
//   3. Inspect arg 1's AST: it must be a `Ref` (single cell) or a
//      `RangeOp` whose left-hand endpoint is a cell `Ref`. The
//      reference's `(sheet, row, col)` becomes the pivot anchor; an
//      empty `sheet` field falls back to `EvalContext::current_sheet()`.
//      Anything else surfaces `#REF!`.
//   4. Resolve the anchor via `pivot::find_pivot_at_anchor`. Missing
//      sheet, missing pivot, or no workbook bound -> `#REF!`. A report
//      blocked behind an occupant is reached through its anchor cell
//      only, and answers `#SPILL!` when the request names the first data
//      cell of the report it would draw, fields outside the named ones
//      left open; `#REF!` otherwise.
//   5. If the pivot's `last_result_` cache is empty, refresh it by
//      calling `pivot::evaluate(*pivot, *cache)`. The `last_result_`
//      slot is `mutable` on `PivotTable` so this works through a const
//      pointer (the lazy form only sees the workbook through
//      `EvalContext::workbook()`, which returns `const Workbook*`).
//   6. Walk the (field, item) pairs:
//        * Locate each `field_text` in the pivot table's `fields()` by
//          `custom_name` (or `source_name`) -- case-sensitive, matching
//          Mac Excel's GETPIVOTDATA exact-match contract.
//        * Determine whether the field is on the row axis or the col
//          axis; retain both the original typed item and its coerced label
//          as a (depth, item) entry on the appropriate axis.
//        * Walk the row hierarchy depth-first to find the item whose
//          ancestors match every recorded row-axis pair by typed identity
//          first, then by a unique display label (in the order declared by
//          `row_field_order`). Same for the col hierarchy; ambiguous labels
//          return `#REF!`.
//        * Naming an axis's outer fields only addresses an item above the
//          leaves and reads the subtotal the report draws for it (row
//          subtotal, column subtotal, or their intersection). Where no
//          subtotal is drawn, or only custom functions are, it is `#REF!`;
//          so is naming an inner field while skipping an outer one.
//        * Naming one axis in full and not mentioning the other at all
//          is not a partial path: it asks for that leaf's total over
//          the whole of the other axis, which is the Grand Total row or
//          column the pivot renders. Those come from
//          `row_leaf_totals` / `col_leaf_totals`, which the evaluator
//          re-aggregates from the source records so a non-additive
//          measure (Average / Max / StdDev) stays correct.
//   7. Locate the data field by display name, falling back to the name
//      of the source column it aggregates -> index `df_idx`. Emit
//      `result.values[row_leaf][col_leaf][df_idx]` reified into the eval
//      arena (see `reify_text` below). With no axis fields the (0, 0)
//      cell is the sole leaf; with axis fields and no pairs at all the
//      answer is the grand total.

#include "eval/getpivotdata_lazy.h"

#include <algorithm>
#include <cassert>
#include <cstddef>
#include <cstdint>
#include <memory>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "eval/coerce.h"
#include "eval/collation.h"
#include "eval/eval_context.h"
#include "eval/eval_profile_scope.h"
#include "eval/lazy_impls.h"
#include "eval/pivot_formula.h"
#include "parser/ast.h"
#include "parser/reference.h"
#include "pivot/drawn_report.h"
#include "pivot/field_lookup.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_evaluator.h"
#include "pivot/pivot_index.h"
#include "pivot/pivot_layout.h"
#include "pivot/pivot_locale.h"
#include "pivot/pivot_result.h"
#include "pivot/pivot_table.h"
#include "pivot/pivot_types.h"
#include "sheet.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

constexpr std::size_t kNoIndex = static_cast<std::size_t>(-1);

// Mac's GETPIVOTDATA returns `#REF!` for nearly every error path: bad
// anchor, unknown data field, unknown item label, an item with no drawn subtotal. The
// only exception is an error argument (which propagates) and a
// non-coercible argument shape (which is reported as `#REF!` by the
// design's MVP rules).
constexpr ErrorCode kPivotRefError = ErrorCode::Ref;

// Drills down to the leftmost cell-`Ref` of a `RangeOp` chain, e.g.
// `A1:B2` -> `A1`. Returns nullptr when the leftmost descendant is not
// a `Ref`. RangeOp lhs is itself permitted to be another RangeOp in
// pathological parser output, so we loop rather than relying on a
// single dereference.
const parser::Reference* anchor_ref_of(const parser::AstNode& node) noexcept {
  const parser::AstNode* cur = &node;
  while (cur->kind() == parser::NodeKind::RangeOp) {
    cur = &cur->as_range_operand(0);
  }
  if (cur->kind() != parser::NodeKind::Ref) {
    return nullptr;
  }
  return &cur->as_ref();
}

// The cell a pivot anchor names: its sheet (empty for the formula's own) and position.
struct AnchorCell {
  std::string_view sheet;
  std::uint32_t row = 0;
  std::uint32_t col = 0;
};

// The anchor of `node`: a written reference, or the reference value a lifted call receives in its place.
std::optional<AnchorCell> anchor_cell_of(const parser::AstNode& node, const EvalContext& ctx) {
  if (const parser::Reference* ref = anchor_ref_of(node)) {
    return AnchorCell{ref->sheet, ref->row, ref->col};
  }
  if (node.kind() != parser::NodeKind::Literal || !node.as_literal().is_ref()) {
    return std::nullopt;
  }
  const RefView view = node.as_literal().as_ref();
  if (view.book != 0U || view.form == RefForm::kGrid || view.area_count == 0U) {
    return std::nullopt;
  }
  const RefArea& area = view.areas[0];
  AnchorCell cell{std::string_view{}, area.row_first, area.col_first};
  if (area.sheet_first != RefArea::kHomeSheet) {
    if (ctx.workbook() == nullptr || area.sheet_first >= ctx.workbook()->sheet_count()) {
      return std::nullopt;
    }
    cell.sheet = ctx.workbook()->sheet(area.sheet_first).name();
  }
  return cell;
}

// Locates `name` in `data_fields`, by display name first and then by the
// name of the source field the entry aggregates. Returns the 0-based
// index, or `kNoIndex` when no data field matches.
//
// Both spellings are accepted because Excel accepts both, and the one it
// writes into a generated formula is the source-column name: a pivot
// whose measure displays as "合計 / Amt" is addressed by Excel's own
// click-generated formula as `GETPIVOTDATA("Amt", ...)`. Display name
// wins so an entry explicitly renamed to another field's column name
// still resolves to itself, and the source-name pass takes the first
// match so two measures over one column (Sum and Average of the same
// field) resolve to the earlier one rather than to nothing.
std::size_t find_data_field_index(const std::vector<pivot::PivotDataField>& data_fields,
                                  const std::vector<pivot::PivotField>& fields, std::string_view name) noexcept {
  for (std::size_t i = 0; i < data_fields.size(); ++i) {
    if (data_fields[i].name == name) {
      return i;
    }
  }
  for (std::size_t i = 0; i < data_fields.size(); ++i) {
    const std::size_t source = data_fields[i].field_index;
    if (source >= fields.size()) {
      continue;
    }
    const pivot::PivotField& field = fields[source];
    if (field.custom_name == name || field.source_name == name) {
      return i;
    }
  }
  return kNoIndex;
}

// Returns the depth (0-based) of `field_idx` inside `axis_order`, or
// `kNoIndex` when the field is not on this axis.
std::size_t depth_in_axis(const std::vector<std::uint32_t>& axis_order, std::size_t field_idx) noexcept {
  for (std::size_t i = 0; i < axis_order.size(); ++i) {
    if (axis_order[i] == field_idx) {
      return i;
    }
  }
  return kNoIndex;
}

struct LookupItem {
  Value value;
  std::string label;
};

std::size_t axis_leaf_count(const pivot::AxisHierarchyNode& node) noexcept {
  std::size_t count = 0;
  std::vector<const pivot::AxisHierarchyNode*> stack{&node};
  while (!stack.empty()) {
    const pivot::AxisHierarchyNode* current = stack.back();
    stack.pop_back();
    if (current->children.empty()) {
      ++count;
      continue;
    }
    for (const pivot::AxisHierarchyNode& child : current->children) {
      stack.push_back(&child);
    }
  }
  return count;
}

// Where a path through an axis hierarchy ends.
struct PathMatch {
  /// The matched leaf's index, or `kNoIndex` when the path ends above the leaves.
  std::size_t leaf_index = kNoIndex;
  /// The matched items' labels from the root: the owner path of an item's subtotal.
  std::vector<std::string> labels;
};

// The one node of `level` that `want` names: typed identity first; a label, collated at the dynamic strength, is a
// fallback only when it identifies one node. A renamed text item's label is its caption, and its source text
// matches as a label too. nullptr when none or more than one matches.
const pivot::AxisHierarchyNode* match_level(const std::vector<pivot::AxisHierarchyNode>& level,
                                            const LookupItem& want) {
  const pivot::AxisHierarchyNode* typed_match = nullptr;
  std::size_t typed_matches = 0;
  const pivot::AxisHierarchyNode* label_match = nullptr;
  std::size_t label_matches = 0;
  for (const pivot::AxisHierarchyNode& node : level) {
    // A group item's identity is its internal number, so it answers to its label only.
    if (node.identity.has_value() && !node.identity_is_group_item && *node.identity == want.value) {
      ++typed_matches;
      typed_match = &node;
    }
    // A renamed item answers to its caption and to the source text it renames.
    const bool renamed_text = node.identity.has_value() && node.identity->is_text() &&
                              node.identity->as_text() != std::string_view(node.label);
    if (collate(node.label, want.label, current_eval_profile(), CollationStrength::kDynamic) == 0 ||
        (renamed_text &&
         collate(node.identity->as_text(), want.label, current_eval_profile(), CollationStrength::kDynamic) == 0)) {
      ++label_matches;
      label_match = &node;
    }
  }

  if (typed_matches != 0U) {
    return typed_matches == 1U ? typed_match : nullptr;
  }
  return label_matches == 1U ? label_match : nullptr;
}

// Walks an axis hierarchy tree following `path`, each level matched by
// `match_level`. The path may end on a leaf or on an item with children; it
// fails when it runs past a leaf or when any level mismatches or is ambiguous.
//
// The leaf index is computed by counting leaves in document order,
// matching the dense indexing used by `pivot::evaluate` in
// `finalize_hierarchy`.
std::optional<PathMatch> walk_hierarchy(const std::vector<pivot::AxisHierarchyNode>& roots,
                                        const std::vector<LookupItem>& path) {
  if (path.empty() || roots.empty()) {
    return std::nullopt;
  }
  assert(eval_profile_scope_active());
  PathMatch out;
  std::size_t leaf_index = 0;
  const std::vector<pivot::AxisHierarchyNode>* level = &roots;
  for (std::size_t depth = 0; depth < path.size(); ++depth) {
    const pivot::AxisHierarchyNode* matched = match_level(*level, path[depth]);
    if (matched == nullptr) {
      return std::nullopt;
    }
    out.labels.push_back(matched->label);

    // Count only siblings before the selected node. Descending into the
    // selected subtree preserves its prefix and avoids repeatedly traversing
    // that subtree at every deeper level.
    for (const pivot::AxisHierarchyNode& node : *level) {
      if (&node == matched) {
        break;
      }
      leaf_index += axis_leaf_count(node);
    }

    if (depth + 1 == path.size()) {
      if (matched->children.empty()) {
        out.leaf_index = leaf_index;
      }
      return out;
    }
    if (matched->children.empty()) {
      // Path expects to descend further, but we're already at a leaf.
      return std::nullopt;
    }
    level = &matched->children;
  }
  return std::nullopt;
}

// How a request addresses one axis.
struct AxisAddress {
  enum class Kind {
    kOpen,      // none of the axis's fields named
    kLeaf,      // every field named: one leaf
    kSubtotal,  // the outer fields only: an item above the leaves
  };
  Kind kind = Kind::kOpen;
  PathMatch match;
};

// Resolves the items a request names on one axis, `path[depth]` per field (unset when not named).
// The named fields must be the axis's outermost ones; nullopt on a skipped field or an unmatched path.
std::optional<AxisAddress> resolve_axis(const std::vector<pivot::AxisHierarchyNode>& roots,
                                        const std::vector<std::optional<LookupItem>>& path) {
  std::size_t named = 0;
  while (named < path.size() && path[named].has_value()) {
    ++named;
  }
  for (std::size_t depth = named; depth < path.size(); ++depth) {
    if (path[depth].has_value()) {
      return std::nullopt;
    }
  }
  if (named == 0) {
    return AxisAddress{};
  }
  std::vector<LookupItem> items;
  items.reserve(named);
  for (std::size_t depth = 0; depth < named; ++depth) {
    items.push_back(*path[depth]);
  }
  std::optional<PathMatch> match = walk_hierarchy(roots, items);
  if (!match.has_value()) {
    return std::nullopt;
  }
  const bool at_leaf = match->leaf_index != kNoIndex;
  if (at_leaf != (named == path.size())) {
    return std::nullopt;
  }
  return AxisAddress{at_leaf ? AxisAddress::Kind::kLeaf : AxisAddress::Kind::kSubtotal, std::move(*match)};
}

// The index of the subtotal the report draws for the item path `labels`, or `kNoIndex` when it draws
// none there or draws custom functions only (a request cannot choose among those).
template <typename Subtotal>
std::size_t drawn_subtotal_index(const std::vector<Subtotal>& subtotals, const std::vector<std::string>& labels) {
  std::size_t found = kNoIndex;
  for (std::size_t i = 0; i < subtotals.size(); ++i) {
    if (subtotals[i].labels != labels) {
      continue;
    }
    if (subtotals[i].aggregation.has_value() || found != kNoIndex) {
      return kNoIndex;
    }
    found = i;
  }
  return found;
}

// Steps 7 and 8: resolves the request's (field, item) paths against `pivot_result` to the slot it reads; nullptr is
// #REF!.
const Value* resolve_request(const pivot::PivotTable& table, const pivot::PivotResult& pivot_result,
                             const std::vector<std::optional<LookupItem>>& row_path,
                             const std::vector<std::optional<LookupItem>>& col_path, std::size_t pair_count,
                             std::size_t df_idx) {
  // 7. Special case: no field/item pairs at all -> grand total. This
  // must run before the per-axis path-completeness check below, which
  // would otherwise reject the bare `=GETPIVOTDATA("Sum of Amount", A3)`
  // shape because the row-axis path slot is unset. Mac's surface for
  // the bare call is the grand total even when axis fields are
  // configured.
  if (pair_count == 0 && (!table.row_field_order().empty() || !table.col_field_order().empty())) {
    if (df_idx < pivot_result.grand_totals.size() && !pivot_result.grand_totals[df_idx].is_blank()) {
      return &pivot_result.grand_totals[df_idx];
    }
    if (df_idx == 0 && !pivot_result.grand_total.is_blank()) {
      return &pivot_result.grand_total;
    }
    return nullptr;
  }

  // 8. Resolve each axis. An axis is left open (none of its fields named), names a leaf (all of its
  // fields), or names an item above the leaves (its outer fields only, outermost first): that
  // request reads the subtotal the report draws for the item, and is refused where none is drawn.
  // Naming fields that skip an outer one is refused.
  //
  // An open axis reads the total over the whole of it, the Grand Total row or column the pivot
  // renders: `=GETPIVOTDATA("Amt", $E$1, "Region", "North")` over a pivot with Qtr on the columns
  // answers North's total across every quarter.
  const std::optional<AxisAddress> row_address = resolve_axis(pivot_result.rows, row_path);
  const std::optional<AxisAddress> col_address = resolve_axis(pivot_result.cols, col_path);
  if (!row_address.has_value() || !col_address.has_value()) {
    return nullptr;
  }
  const bool has_row_axis = !table.row_field_order().empty();
  const bool has_col_axis = !table.col_field_order().empty();

  std::size_t row_subtotal = kNoIndex;
  if (row_address->kind == AxisAddress::Kind::kSubtotal) {
    row_subtotal = drawn_subtotal_index(pivot_result.row_subtotals, row_address->match.labels);
    if (row_subtotal == kNoIndex) {
      return nullptr;
    }
  }
  std::size_t col_subtotal = kNoIndex;
  if (col_address->kind == AxisAddress::Kind::kSubtotal) {
    col_subtotal = drawn_subtotal_index(pivot_result.col_subtotals, col_address->match.labels);
    if (col_subtotal == kNoIndex) {
      return nullptr;
    }
  }
  const std::size_t row_leaf = row_address->kind == AxisAddress::Kind::kLeaf ? row_address->match.leaf_index : 0U;
  const std::size_t col_leaf = col_address->kind == AxisAddress::Kind::kLeaf ? col_address->match.leaf_index : 0U;
  // The data field's slot of `slots`; nullptr when the result holds none.
  const auto read_slot = [&](const std::vector<Value>& slots) -> const Value* {
    return df_idx < slots.size() ? &slots[df_idx] : nullptr;
  };
  const auto read = [&](const std::vector<std::vector<Value>>& cells, std::size_t index) -> const Value* {
    return index < cells.size() ? read_slot(cells[index]) : nullptr;
  };

  // A row item's subtotal row: across the open column axis, at a column leaf, or at a column subtotal.
  if (row_subtotal != kNoIndex) {
    const pivot::RowSubtotal& subtotal = pivot_result.row_subtotals[row_subtotal];
    if (col_subtotal != kNoIndex) {
      return read(subtotal.col_subtotal_values, col_subtotal);
    }
    if (col_address->kind == AxisAddress::Kind::kLeaf) {
      return read(subtotal.col_values, col_leaf);
    }
    return read_slot(subtotal.values);
  }
  // A column item's subtotal column: at a row leaf, or its own total over the open row axis.
  if (col_subtotal != kNoIndex) {
    const pivot::ColSubtotal& subtotal = pivot_result.col_subtotals[col_subtotal];
    if (row_address->kind == AxisAddress::Kind::kLeaf) {
      return read(subtotal.values, row_leaf);
    }
    return read_slot(subtotal.total);
  }

  // One axis named, the other left open: read the leaf's own total. The
  // evaluator re-aggregates these from the source records rather than
  // summing the row's cells, which is what keeps a non-additive measure
  // (Average / Max / StdDev) correct here.
  const bool row_complete = row_address->kind == AxisAddress::Kind::kLeaf;
  const bool col_complete = col_address->kind == AxisAddress::Kind::kLeaf;
  if (row_complete && has_col_axis && !col_complete) {
    return read(pivot_result.row_leaf_totals, row_leaf);
  }
  if (col_complete && has_row_axis && !row_complete) {
    return read(pivot_result.col_leaf_totals, col_leaf);
  }
  if ((has_row_axis && !row_complete) || (has_col_axis && !col_complete)) {
    return nullptr;
  }

  if (row_leaf >= pivot_result.values.size()) {
    return nullptr;
  }
  return read(pivot_result.values[row_leaf], col_leaf);
}

// True when `node` is the item `ref`: typed identity and group-item flag.
bool is_item(const pivot::AxisHierarchyNode& node, const pivot::PivotItemRef& ref) {
  return node.identity.has_value() && node.identity_is_group_item == ref.is_group_item &&
         *node.identity == ref.identity;
}

// True when the items `path` names on one axis reach `first`, the first data cell's items on it: the named fields
// are a run ending at `first`'s last item, and each field outside the run takes `first`'s item.
bool names_first_items(const std::vector<pivot::AxisHierarchyNode>& roots,
                       const std::vector<std::optional<LookupItem>>& path,
                       const std::vector<pivot::PivotItemRef>& first) {
  std::size_t run = first.size();
  for (std::size_t depth = 0; depth < path.size(); ++depth) {
    if (path[depth].has_value()) {
      if (depth >= first.size()) {
        return false;
      }
      run = std::min(run, depth);
    }
  }
  if (run == first.size()) {
    return first.empty();
  }
  const std::vector<pivot::AxisHierarchyNode>* level = &roots;
  for (std::size_t depth = 0; depth < first.size(); ++depth) {
    const auto item = std::find_if(level->begin(), level->end(),
                                   [&](const pivot::AxisHierarchyNode& node) { return is_item(node, first[depth]); });
    if (item == level->end()) {
      return false;
    }
    if (depth >= run && (!path[depth].has_value() || match_level(*level, *path[depth]) != &*item)) {
      return false;
    }
    level = &item->children;
  }
  return true;
}

// True when a request names the first data cell (first body row, first data column) of the report the table would
// draw, with fields outside the named ones left open.
bool requests_first_data_cell(const pivot::PivotTable& table, const pivot::PivotResult& pivot_result,
                              const pivot::PivotLayoutOptions& options,
                              const std::vector<std::optional<LookupItem>>& row_path,
                              const std::vector<std::optional<LookupItem>>& col_path, std::size_t df_idx) {
  Expected<pivot::CellItemPath, Error> first = pivot::first_data_cell_item_path(table, pivot_result, options);
  return first && first.value().data_field == df_idx &&
         names_first_items(pivot_result.rows, row_path, first.value().row_items) &&
         names_first_items(pivot_result.cols, col_path, first.value().col_items);
}

}  // namespace

Value eval_getpivotdata_lazy(const parser::AstNode& call, Arena& arena, const FunctionRegistry& registry,
                             const EvalContext& ctx) {
  const std::uint32_t arity = call.as_call_arity();
  // Required: data_field + pivot_anchor. Optional: any number of
  // (field, item) pairs; an unpaired trailing field is #REF!, after the field errors below.
  if (arity < 2U) {
    return Value::error(kPivotRefError);
  }

  // 1. Evaluate data field name (eager). An error read from a cell names no
  // data field; an error from any other expression propagates.
  const Value data_field_v = eval_node(call.as_call_arg(0), arena, registry, ctx);
  if (data_field_v.is_error()) {
    return call.as_call_arg(0).kind() == parser::NodeKind::Ref ? Value::error(kPivotRefError) : data_field_v;
  }
  Expected<std::string, ErrorCode> data_field_text = coerce_to_text(data_field_v);
  if (!data_field_text) {
    // coerce_to_text yields #VALUE! for arrays / refs / lambdas; remap
    // to the GETPIVOTDATA-specific #REF! surface.
    return Value::error(kPivotRefError);
  }

  // 2. Inspect anchor AST: must be a Ref or a RangeOp's leftmost Ref.
  const parser::AstNode& anchor_node = call.as_call_arg(1);
  // First evaluate it speculatively for error propagation: any error
  // hidden inside (e.g. a malformed cross-sheet ref the parser turned
  // into a placeholder, or an arithmetic expression) must surface
  // before the structural check rejects the shape.
  const std::optional<AnchorCell> anchor = anchor_cell_of(anchor_node, ctx);
  if (!anchor.has_value()) {
    // Eager-evaluate so an embedded error (e.g. =GETPIVOTDATA("F", 1/0))
    // propagates instead of being masked by the structural #REF!.
    const Value v = eval_node(anchor_node, arena, registry, ctx);
    if (v.is_error()) {
      return v;
    }
  }

  // An error in a field name propagates ahead of the argument-shape #REF! and the pivot lookup;
  // an error in an item does not.
  for (std::uint32_t i = 2U; i < arity; i += 2U) {
    const Value field = eval_node(call.as_call_arg(i), arena, registry, ctx);
    if (field.is_error()) {
      return field;
    }
  }
  if (!anchor.has_value() || ((arity - 2U) % 2U) != 0U) {
    return Value::error(kPivotRefError);
  }

  // Anchor sheet identity: explicit sheet qualifier wins; otherwise
  // fall back to the bound current sheet. An unbound context can never
  // address a pivot, so surface #REF!.
  std::string_view sheet_name = anchor->sheet;
  if (sheet_name.empty()) {
    if (ctx.current_sheet() == nullptr) {
      return Value::error(kPivotRefError);
    }
    sheet_name = ctx.current_sheet()->name();
  }

  // 3. Locate the pivot table covering (sheet, row, col).
  if (ctx.workbook() == nullptr) {
    return Value::error(kPivotRefError);
  }
  const pivot::PivotTable* table = pivot::find_pivot_at_anchor(*ctx.workbook(), sheet_name, anchor->row, anchor->col);
  if (table == nullptr) {
    return Value::error(kPivotRefError);
  }
  // A report withheld behind an occupant has no cells to read; only its anchor still names it (step 9).
  const bool blocked = table->blocked().has_value();
  if (blocked && (anchor->row != table->anchor_row() || anchor->col != table->anchor_col())) {
    return Value::error(kPivotRefError);
  }

  // 4. Refresh the result cache on demand. The pivot evaluator owns
  // the lifetime of the produced text values via its `text_storage`
  // deque; we keep that result on the table for subsequent lookups.
  const pivot::PivotCache* cache = ctx.workbook()->find_pivot_cache(table->pivot_cache_id());
  if (cache == nullptr) {
    return Value::error(kPivotRefError);
  }
  std::shared_ptr<const pivot::PivotResult> result;
  // A report Excel keeps as drawn answers from its cells, not from records that cannot be laid out.
  if (pivot::report_kept_as_drawn(*cache)) {
    if (blocked) {
      return Value::error(kPivotRefError);
    }
    const Sheet* sheet = ctx.workbook()->sheet_by_name(sheet_name);
    if (sheet == nullptr) {
      return Value::error(kPivotRefError);
    }
    Expected<pivot::PivotResult, Error> drawn = pivot::drawn_result(*table, *cache, *sheet);
    if (!drawn) {
      return Value::error(kPivotRefError);
    }
    result = std::make_shared<const pivot::PivotResult>(std::move(drawn.value()));
  } else {
    result = table->last_result();
  }
  if (!result) {
    // The workbook's locale decides how an axis group with no source value is
    // named, and that label is what the (field, item) pairs below match, so it
    // has to be resolved before the hierarchy is built.
    PivotFormulaEvaluator formulas;
    Expected<pivot::PivotResult, Error> evaluated =
        pivot::evaluate(*table, *cache, pivot::pivot_layout_options_for(ctx.workbook()->excel_profile()),
                        pivot::PivotFilterEnv{ctx.pinned_now(), ctx.date1904(), &ctx.workbook()->styles(), &formulas});
    if (!evaluated) {
      // Hide internal evaluator error codes behind the Mac-visible
      // GETPIVOTDATA surface.
      return Value::error(kPivotRefError);
    }
    // Evaluation is intentionally outside the table lock. Multiple cells
    // may compute the same immutable result, but publishing only replaces a
    // shared snapshot; any reader that already acquired one stays valid.
    table->set_last_result(std::move(evaluated.value()));
    result = table->last_result();
  }
  if (!result) {
    return Value::error(kPivotRefError);
  }
  const pivot::PivotResult& pivot_result = *result;

  // 5. Evaluate the optional (field, item) pairs and bucket them by
  // axis. Each pair is keyed by the field's depth on its axis so we
  // can sort them into row_field_order / col_field_order order.
  const std::size_t pair_count = (arity - 2U) / 2U;
  // Retain both the original typed item and its display label. Paths are
  // filled by axis depth; step 8 decides what the unset depths leave open.
  std::vector<std::optional<LookupItem>> row_path(table->row_field_order().size());
  std::vector<std::optional<LookupItem>> col_path(table->col_field_order().size());

  for (std::size_t p = 0; p < pair_count; ++p) {
    const parser::AstNode& field_node = call.as_call_arg(2U + 2U * static_cast<std::uint32_t>(p));
    const parser::AstNode& item_node = call.as_call_arg(2U + 2U * static_cast<std::uint32_t>(p) + 1U);

    const Value fv = eval_node(field_node, arena, registry, ctx);
    if (fv.is_error()) {
      return fv;
    }
    const Value iv = eval_node(item_node, arena, registry, ctx);
    if (iv.is_error()) {
      return iv;
    }

    Expected<std::string, ErrorCode> field_text = coerce_to_text(fv);
    if (!field_text) {
      return Value::error(kPivotRefError);
    }
    Expected<std::string, ErrorCode> item_text = coerce_to_text(iv);
    if (!item_text) {
      return Value::error(kPivotRefError);
    }

    const std::optional<std::size_t> fi = pivot::find_unique_field_by_name(*table, field_text.value());
    if (!fi.has_value()) {
      return Value::error(kPivotRefError);
    }
    const std::size_t row_depth = depth_in_axis(table->row_field_order(), *fi);
    const std::size_t col_depth = depth_in_axis(table->col_field_order(), *fi);
    LookupItem lookup_item{iv, std::move(item_text.value())};
    if (row_depth != kNoIndex) {
      if (row_path[row_depth].has_value()) {
        // Caller addressed the same field twice: ambiguous, refuse.
        return Value::error(kPivotRefError);
      }
      row_path[row_depth] = std::move(lookup_item);
    } else if (col_depth != kNoIndex) {
      if (col_path[col_depth].has_value()) {
        return Value::error(kPivotRefError);
      }
      col_path[col_depth] = std::move(lookup_item);
    } else {
      // Field is on neither row nor col axis (or doesn't exist).
      // Page-axis / data-axis fields are not addressable by GETPIVOTDATA
      // in the MVP -- they'd require routing through filter state,
      // which is deferred. Surface #REF! to mirror Mac's response when
      // the field is on an axis it does not expect.
      return Value::error(kPivotRefError);
    }
  }

  // 6. Locate the data field, then read the value matrix. With no
  // row/col axis fields the value matrix is 1x1xN_data; with axis
  // fields the (row_leaf, col_leaf) coordinates address the correct
  // cell. Either way, the third index is the data-field slot.
  const std::size_t df_idx = find_data_field_index(table->data_fields(), table->fields(), data_field_text.value());
  if (df_idx == kNoIndex) {
    return Value::error(kPivotRefError);
  }

  // A blocked report draws no cells. Through its anchor a request shows #SPILL! when it names the first data
  // cell of the report the table would draw, fields outside the named ones left open, and #REF! otherwise.
  if (blocked) {
    const pivot::PivotLayoutOptions options = pivot::pivot_layout_options_for(ctx.workbook()->excel_profile());
    return requests_first_data_cell(*table, pivot_result, options, row_path, col_path, df_idx)
               ? Value::error(ErrorCode::Spill)
               : Value::error(kPivotRefError);
  }

  const Value* slot = resolve_request(*table, pivot_result, row_path, col_path, pair_count, df_idx);
  if (slot == nullptr) {
    return Value::error(kPivotRefError);
  }
  // PivotResult text is backed by its cache storage, so returned Text values
  // are copied into the evaluator's arena before leaving this function.
  return adopt_text_into(arena, *slot);
}

}  // namespace eval
}  // namespace formulon
