//
// Keeps the recalc engine's dependency graph in step with the workbook's
// formulas when its structure changes: full and scoped re-registration, and
// the reference scans that decide which formulas a change affects.

#include "workbook_formula_index.h"

#include <algorithm>
#include <atomic>
#include <cassert>
#include <cstddef>
#include <cstdint>
#include <memory>
#include <optional>
#include <set>
#include <string>
#include <string_view>
#include <tuple>
#include <unordered_set>
#include <utility>
#include <vector>

#include "auto_filter.h"
#include "cell.h"
#include "cf/cf_rule_traits.h"
#include "cf/cf_types.h"
#include "defined_name.h"
#include "eval/array_context.h"
#include "eval/builtin_names.h"
#include "eval/dep_extractor.h"
#include "eval/host_tokens.h"
#include "eval/recalc_engine.h"
#include "eval/spill_committer.h"
#include "formula_tree.h"
#include "merge_range.h"
#include "parser/ast.h"
#include "sheet.h"
#include "sheet_metadata.h"
#include "sheet_name.h"
#include "table.h"
#include "utils/arena.h"
#include "utils/formula_text.h"
#include "utils/index_sort.h"
#include "utils/strings.h"
#include "workbook.h"
#include "workbook_internal.h"

namespace formulon {

parser::AstNode* parse_indexable_formula(std::string_view body, Arena& arena) {
  return eval::parse_formula_entry(body, arena);
}

// Parses stored formula text (leading '=' optional) into `arena`, resetting it
// first. Null when the body is empty (the arena is then left untouched) or
// does not parse.
parser::AstNode* parse_stored_formula(std::string_view text, Arena& arena) {
  text = strip_formula_prefix(text);
  if (text.empty()) {
    return nullptr;
  }
  arena.reset();
  return parse_indexable_formula(text, arena);
}

const parser::AstNode* cell_formula_root(const Cell& cell, Arena& arena) {
  return cell.tree != nullptr ? &cell.tree->root() : parse_stored_formula(cell.formula_text, arena);
}

namespace {

// Stored formula `text` (already in its stored spelling) with its parse.
PreparedFormula prepare_stored_formula(std::string text) {
  PreparedFormula prepared(std::move(text));
  const std::string_view body = strip_formula_prefix(prepared.text);
  prepared.root = body.empty() ? nullptr : parse_indexable_formula(body, prepared.arena);
  return prepared;
}

}  // namespace

std::unique_ptr<FormulaTree> keep_formula_tree(PreparedFormula& formula, const FormulaTree::Ledger& ledger) {
  return FormulaTree::keep(std::move(formula.arena), formula.root, ledger, Workbook::kKeptTreeBudget);
}

void rewrite_cell_formula_text(Sheet& sheet, std::uint32_t row, std::uint32_t col, std::string text,
                               const FormulaTree::Ledger& ledger) {
  // A spent budget keeps no tree, so the parse would only be thrown away.
  if (ledger == nullptr || ledger->load(std::memory_order_relaxed) >= Workbook::kKeptTreeBudget) {
    sheet.set_cell_formula_text(row, col, std::move(text));
    return;
  }
  PreparedFormula prepared = prepare_stored_formula(std::move(text));
  std::unique_ptr<FormulaTree> tree = keep_formula_tree(prepared, ledger);
  sheet.set_cell_formula_text(row, col, std::move(prepared.text), std::move(tree));
}

std::optional<FrozenBlock> read_committed_spill(const Sheet& sheet, eval::CellNodeId cell, Arena& arena) {
  std::vector<Value> cells;
  std::uint32_t rows = 0U;
  std::uint32_t cols = 0U;
  if (!sheet.read_spill_region_at_anchor(cell.row, cell.col, arena, cells, &rows, &cols)) {
    return std::nullopt;
  }
  const Value value =
      arena.exhausted()
          ? Value::error(ErrorCode::Num)
          : eval::detail::array_value_or_num_error(eval::detail::make_array_value(arena, rows, cols, cells));
  return FrozenBlock{cell, value, std::nullopt};
}

std::optional<FrozenBlock> freeze_spill(const Sheet& sheet, eval::CellNodeId cell, Arena& arena) {
  if (std::optional<BlockedSpillFootprint> blocked = sheet.blocked_spill_footprint_at(cell.row, cell.col)) {
    return FrozenBlock{cell, Value::blank(), blocked};
  }
  return read_committed_spill(sheet, cell, arena);
}

void commit_frozen_block(Sheet& sheet, const FrozenBlock& block) {
  if (block.blocked.has_value()) {
    BlockedSpillFootprint footprint = *block.blocked;
    footprint.anchor_row = block.cell.row;
    footprint.anchor_col = block.cell.col;
    sheet.restore_blocked_spill_footprints({footprint});
    return;
  }
  eval::SpillCommitter committer(&sheet, block.cell.row, block.cell.col);
  sheet.set_cell_cached_value(block.cell.row, block.cell.col, committer.commit(block.value));
}

void mirror_committed_spills(std::vector<Sheet>& sheets, std::size_t from_sheet, std::size_t to_sheet) {
  Arena arena;
  const Sheet& from = sheets[from_sheet];
  Sheet& to = sheets[to_sheet];
  for (const SpillFootprint& footprint : from.committed_spill_footprints()) {
    if (std::optional<FrozenBlock> block =
            read_committed_spill(from, make_node(to_sheet, footprint.anchor_row, footprint.anchor_col), arena)) {
      commit_frozen_block(to, *block);
    }
  }
}

TakenCycleState take_cycle_state(const std::vector<Sheet>& sheets, const eval::RecalcEngine::LockedMutator& mutator,
                                 const Workbook& workbook, Arena& arena,
                                 const std::vector<std::uint32_t>* new_to_old_sheet) {
  TakenCycleState state{mutator.take_cycle_state(), {}};
  if (state.cells.empty()) {
    return state;
  }
  if (new_to_old_sheet != nullptr) {
    std::vector<std::optional<std::uint16_t>> old_to_new;
    for (std::size_t new_sheet = 0; new_sheet < new_to_old_sheet->size(); ++new_sheet) {
      const std::uint32_t old_sheet = (*new_to_old_sheet)[new_sheet];
      if (old_to_new.size() <= old_sheet) {
        old_to_new.resize(static_cast<std::size_t>(old_sheet) + 1U);
      }
      old_to_new[old_sheet] = static_cast<std::uint16_t>(new_sheet);
    }
    auto kept = state.cells.begin();
    for (auto current = state.cells.begin(); current != state.cells.end(); ++current) {
      const std::uint16_t old_sheet = current->cell.sheet_id;
      if (old_sheet >= old_to_new.size() || !old_to_new[old_sheet].has_value()) {
        continue;
      }
      current->cell.sheet_id = *old_to_new[old_sheet];
      if (kept != current) {
        *kept = std::move(*current);
      }
      ++kept;
    }
    state.cells.erase(kept, state.cells.end());
  }
  // With iteration on nothing is frozen, so only the registrations travel.
  if (workbook.iterative_options().runs_passes()) {
    return state;
  }
  for (const eval::CycleCellState& cell_state : state.cells) {
    const eval::CellNodeId cell = cell_state.cell;
    assert(cell.sheet_id < sheets.size());
    const Sheet& sheet = sheets[cell.sheet_id];
    if (std::optional<FrozenBlock> block = freeze_spill(sheet, cell, arena)) {
      state.blocks.push_back(std::move(*block));
    }
  }
  return state;
}

void restore_cycle_state(std::vector<Sheet>& sheets, const eval::RecalcEngine::LockedMutator& mutator,
                         TakenCycleState state) {
  if (state.cells.empty()) {
    assert(state.blocks.empty());
    return;
  }
  mutator.install_cycle_state(std::move(state.cells));
  // Overlapping blocks claim their cells in address order.
  sort_by_index(state.blocks, [](const FrozenBlock& lhs, const FrozenBlock& rhs) {
    return eval::CellNodeIdOrder{}(lhs.cell, rhs.cell);
  });
  for (const FrozenBlock& block : state.blocks) {
    assert(block.cell.sheet_id < sheets.size());
    commit_frozen_block(sheets[block.cell.sheet_id], block);
  }
}

namespace {

// Moves host subscriptions from each formula cell's pre-reorder sheet id to its current one; a cell on a removed
// sheet is not visited, so its calls are cancelled by the next sweep.
void carry_host_touches_across_sheet_reorder(const std::vector<Sheet>& sheets, const Workbook& workbook,
                                             const std::vector<std::uint32_t>& new_to_old_sheet) {
  eval::HostTokenStore& store = workbook.host_tokens();
  std::vector<std::pair<eval::CellNodeId, eval::HostTouchSet>> carried;
  for (std::size_t sheet_idx = 0; sheet_idx < sheets.size(); ++sheet_idx) {
    for (const auto& [row, cells] : sheets[sheet_idx].rows()) {
      for (const auto& [col, cell] : cells) {
        if (cell.formula_text.empty()) {
          continue;
        }
        const auto column = static_cast<std::uint32_t>(col);
        eval::HostTouchSet touches = store.capture_touches(make_node(new_to_old_sheet[sheet_idx], row, column));
        if (!touches.empty()) {
          carried.emplace_back(make_node(sheet_idx, row, column), std::move(touches));
        }
      }
    }
  }
  // Every pre-reorder key is dropped before any carried set lands, so a reused sheet id never merges two cells.
  store.suspend_all_cells();
  for (const auto& [node, touches] : carried) {
    store.commit_cell(node, touches);
  }
}

}  // namespace

// Rebuilds the dependency graph from scratch after a sheet permutation.
//
// A `CellNodeId.sheet_id` is the workbook-relative sheet index, so
// removing or moving a sheet invalidates the `sheet_id` of every node on
// every shifted sheet at once. Patching individual edges is error-prone
// (the pre-move ids no longer name the right sheet once the vector has
// been reordered), so the safe baseline is to drop the whole graph and
// re-register each formula against its current position. Every formula
// cell is then marked dirty so the next recalc re-evaluates against the
// rearranged workbook — matching Excel's post-rearrange recalculation.
//
// Every spill is cleared. Cycle registrations follow their cells to the
// current sheet ids, and with iteration off the committed or blocked spills
// of those cells are recommitted there.
//
// Precondition: the caller holds the engine mutex for the lifetime of the
// `LockedMutator&`, and `sheets` is already in its final post-permutation
// order. `new_to_old_sheet` maps each current sheet index to its index before
// the permutation; null means no sheet was renumbered. A non-null
// `relocation` moves the cycle registrations and their spill state of cells a
// move inside one sheet relocated; the spill state is read at the cells
// before the move, so the caller leaves the sheet's spill table in place.
void reindex_all_formulas(std::vector<Sheet>& sheets, const eval::RecalcEngine::LockedMutator& mutator,
                          const Workbook& workbook, const std::vector<std::uint32_t>* new_to_old_sheet,
                          const eval::CellRelocation* relocation) {
  Arena cycle_arena;
  TakenCycleState cycle_state = take_cycle_state(sheets, mutator, workbook, cycle_arena, new_to_old_sheet);
  if (relocation != nullptr) {
    const auto removed_cell = [relocation](eval::CycleCellState& entry) { return !relocation->relocate(entry.cell); };
    const auto removed_block = [relocation](FrozenBlock& block) { return !relocation->relocate(block.cell); };
    cycle_state.cells.erase(std::remove_if(cycle_state.cells.begin(), cycle_state.cells.end(), removed_cell),
                            cycle_state.cells.end());
    cycle_state.blocks.erase(std::remove_if(cycle_state.blocks.begin(), cycle_state.blocks.end(), removed_block),
                             cycle_state.blocks.end());
  }
  if (new_to_old_sheet != nullptr) {
    carry_host_touches_across_sheet_reorder(sheets, workbook, *new_to_old_sheet);
  }
  // Defined-name retargets and sheet permutations invalidate every cached
  // formula result. Clear both committed and blocked spill geometry before
  // rebuilding edges; otherwise a NameRef that changed from SEQUENCE to a
  // scalar expression could leave stale phantom values visible to a range
  // watcher. Structural row/column edits snapshot and restore blocked
  // records around this helper, so their pending-spill contract is retained.
  for (Sheet& sheet : sheets) {
    sheet.clear_all_spills();
  }
  mutator.reset_graph();
  Arena parser_arena;
  for (std::size_t sheet_idx = 0; sheet_idx < sheets.size(); ++sheet_idx) {
    const Sheet& sheet = sheets[sheet_idx];
    for (const auto& [row, cells] : sheet.rows()) {
      for (const auto& [col, cell] : cells) {
        if (cell.formula_text.empty()) {
          continue;
        }
        const eval::CellNodeId node = make_node(sheet_idx, row, static_cast<std::uint32_t>(col));
        if (const parser::AstNode* root = cell_formula_root(cell, parser_arena); root != nullptr) {
          mutator.register_formula(node, *root, workbook);
        }
        // Every formula cell recomputes after a rearrangement, regardless
        // of whether its refs changed.
        mutator.mark_dirty(node);
      }
    }
  }
  restore_cycle_state(sheets, mutator, std::move(cycle_state));
}

namespace {

// Which reference spelling `references_any` compares against its candidates.
enum class RefKind : std::uint8_t { kName, kTable, kSheet };

// True once `visit(kind, spelling)` holds for a reference in `node`'s subtree. A name is a `NameRef`, a `[0]!Name`
// or a `Call` callee (a LAMBDA-valued defined name is called as `Fn(args)`; a
// built-in callee simply matches no defined name); a table is a
// `StructuredRef`'s table specifier. Node-kind coverage mirrors
// `parser::TransformNode` (ast_shift.cpp) exhaustively, so a reference nested
// inside any expression form (calls, LET/LAMBDA bodies, array literals,
// unions...) is found; a reference shadowed by an enclosing LET/LAMBDA
// parameter of the same spelling still counts -- treating it as a real
// reference only costs an unnecessary reindex, never a missed one.
template <typename Visit>
bool any_reference(const parser::AstNode& node, const Visit& matches) {
  switch (node.kind()) {
    case parser::NodeKind::NameRef:
      return matches(RefKind::kSheet, node.as_name_sheet()) || matches(RefKind::kName, node.as_name());
    case parser::NodeKind::StructuredRef:
      return matches(RefKind::kTable, node.as_structured_ref_table());
    case parser::NodeKind::ExternalRef:
      // External workbook sheets and literals are outside this workbook. The
      // self-book form is a defined-name spelling and has no sheet qualifier.
      return parser::is_self_book_name_ref(node) && matches(RefKind::kName, node.as_external_ref_name());
    case parser::NodeKind::Literal:
    case parser::NodeKind::ErrorLiteral:
    case parser::NodeKind::ErrorPlaceholder:
      return false;
    case parser::NodeKind::Ref:
      return matches(RefKind::kSheet, node.as_ref().sheet);
    case parser::NodeKind::SpillRef:
      if (node.as_spill_ref_anchor_expr() == nullptr) {
        return matches(RefKind::kSheet, node.as_spill_ref().sheet);
      }
      break;
    case parser::NodeKind::Ref3D:
      return matches(RefKind::kSheet, node.as_ref3d_sheet_begin()) ||
             matches(RefKind::kSheet, node.as_ref3d_sheet_end());
    case parser::NodeKind::Call:
      if (matches(RefKind::kName, node.as_call_name())) {
        return true;
      }
      break;
    default:
      break;
  }

  return parser::any_child_node(node, [&](const parser::AstNode& child) { return any_reference(child, matches); });
}

// True once any entry of `candidates` (any spelling that could resolve to it) is named by a reference of `kind`.
bool references_any(const parser::AstNode& node, const std::vector<std::string>& candidates, RefKind kind) {
  return any_reference(node, [&](RefKind ref_kind, std::string_view ref) {
    return ref_kind == kind && std::any_of(candidates.begin(), candidates.end(),
                                           [&](const std::string& n) { return sheet_names::write_collides(n, ref); });
  });
}

// Every name spelling `references_any_name` compares, for the table's mention map.
void list_name_mentions(const parser::AstNode& root, std::vector<std::string_view>& out) {
  any_reference(root, [&out](RefKind kind, std::string_view ref) {
    if (kind == RefKind::kName) {
      out.push_back(ref);
    }
    return false;
  });
}

}  // namespace

bool references_any_name(const parser::AstNode& root, const std::vector<std::string>& candidates) {
  return references_any(root, candidates, RefKind::kName);
}

namespace {

bool references_any_table(const parser::AstNode& root, const std::vector<std::string>& candidates) {
  return references_any(root, candidates, RefKind::kTable);
}

bool references_unresolved_table(const parser::AstNode& node, const Workbook& workbook,
                                 const std::vector<std::string>& candidates) {
  if (node.kind() == parser::NodeKind::StructuredRef) {
    const std::string_view table = node.as_structured_ref_table();
    if (sheet_names::resolve_table(workbook.tables(), table) == sheet_names::kNotFound &&
        std::any_of(candidates.begin(), candidates.end(),
                    [table](const std::string& name) { return sheet_names::write_collides(name, table); })) {
      return true;
    }
  }
  return parser::any_child_node(node, [&workbook, &candidates](const parser::AstNode& child) {
    return references_unresolved_table(child, workbook, candidates);
  });
}

#ifndef NDEBUG
bool static_dependencies_equal(eval::ExtractedDeps lhs, eval::ExtractedDeps rhs) {
  const auto range_less = [](const eval::CellRangeDependency& a, const eval::CellRangeDependency& b) {
    return std::tie(a.sheet_id, a.row_first, a.row_last, a.col_first, a.col_last) <
           std::tie(b.sheet_id, b.row_first, b.row_last, b.col_first, b.col_last);
  };
  const auto span_less = [](const eval::ThreeDSheetSpanDependency& a, const eval::ThreeDSheetSpanDependency& b) {
    return std::tie(a.sheet_first, a.sheet_last) < std::tie(b.sheet_first, b.sheet_last);
  };
  eval::sort_cell_ids(lhs.cell_deps);
  eval::sort_cell_ids(rhs.cell_deps);
  sort_by_index(lhs.range_deps, range_less);
  sort_by_index(rhs.range_deps, range_less);
  sort_by_index(lhs.three_d_spans, span_less);
  sort_by_index(rhs.three_d_spans, span_less);
  return lhs.cell_deps == rhs.cell_deps && lhs.range_deps == rhs.range_deps && lhs.three_d_spans == rhs.three_d_spans;
}
#endif

void reindex_formula_cells(std::vector<Sheet>& sheets, const eval::RecalcEngine::LockedMutator& mutator,
                           const Workbook& workbook, const std::vector<eval::CellNodeId>& cells) {
  if (cells.empty()) {
    return;
  }
  Arena cycle_arena;
  TakenCycleState cycle_state = take_cycle_state(sheets, mutator, workbook, cycle_arena);
  Arena parser_arena;
  for (const eval::CellNodeId node : cells) {
    if (node.sheet_id >= sheets.size()) {
      continue;
    }
    const Cell* cell = sheets[node.sheet_id].cell_at(node.row, node.col);
    if (cell == nullptr || cell->formula_text.empty()) {
      continue;
    }
    const parser::AstNode* root = cell_formula_root(*cell, parser_arena);
    if (root != nullptr) {
      mutator.register_formula(node, *root, workbook);
    }
    mutator.mark_dirty(node);
  }
  restore_cycle_state(sheets, mutator, std::move(cycle_state));
}

bool references_any_sheet(const parser::AstNode& root, const std::vector<std::string>& candidates) {
  return references_any(root, candidates, RefKind::kSheet);
}

bool contains_affected_name(const std::vector<std::string>& affected, std::string_view candidate) {
  return std::any_of(affected.begin(), affected.end(),
                     [&](const std::string& name) { return sheet_names::write_collides(name, candidate); });
}

}  // namespace

std::vector<std::size_t> defined_names_maybe_referencing(const DefinedNameTable& defined_names,
                                                         const std::vector<std::string>& names) {
  std::vector<std::uint32_t> found = defined_names.unparsed(&eval::parse_name_body, &list_name_mentions);
  for (const std::string& name : names) {
    const std::vector<std::uint32_t> mentions =
        defined_names.mentioning(name, &eval::parse_name_body, &list_name_mentions);
    found.insert(found.end(), mentions.begin(), mentions.end());
  }
  sort_by_index(found, [](std::uint32_t lhs, std::uint32_t rhs) { return lhs < rhs; });
  found.erase(std::unique(found.begin(), found.end()), found.end());
  return std::vector<std::size_t>(found.begin(), found.end());
}

std::vector<std::pair<std::uint32_t, std::uint32_t>> formula_cells_maybe_referencing(
    Sheet& sheet, const std::vector<std::string>& names, bool with_unparsed) {
  std::vector<std::pair<std::uint32_t, std::uint32_t>> cells =
      sheet.formula_cells_mentioning(names, with_unparsed, &cell_formula_root, &list_name_mentions);
#ifndef NDEBUG
  if (sheet.formula_cell_count() <= kScanCheckEntries) {
    Arena arena;
    for (const auto& [row, row_cells] : sheet.rows()) {
      for (const auto& [col, cell] : row_cells) {
        if (cell.formula_text.empty()) {
          continue;
        }
        const parser::AstNode* root = cell_formula_root(cell, arena);
        if (root == nullptr ? with_unparsed : references_any_name(*root, names)) {
          [[maybe_unused]] const std::pair<std::uint32_t, std::uint32_t> at{row, static_cast<std::uint32_t>(col)};
          assert(std::binary_search(cells.begin(), cells.end(), at) && "the mention index misses a cell");
        }
      }
    }
  }
#endif
  return cells;
}

namespace {

#ifndef NDEBUG
// The fixpoint `close_affected_names` reproduces: whole-table passes until one adds nothing.
std::vector<std::string> close_affected_names_by_scan(const DefinedNameTable& defined_names,
                                                      std::vector<std::string> affected) {
  bool grew = true;
  while (grew) {
    grew = false;
    for (const DefinedName& entry : defined_names.entries()) {
      if (contains_affected_name(affected, entry.name)) {
        continue;
      }
      const parser::AstNode* root = defined_names.parsed_body(entry, &eval::parse_name_body);
      if (root != nullptr && references_any_name(*root, affected)) {
        affected.emplace_back(entry.name);
        grew = true;
      }
    }
  }
  return affected;
}
#endif

}  // namespace

// Visits the entries the scan above would, in its order, but only those whose body mentions an affected name:
// an entry examined and refused is posted again only when a name it mentions joins, which is the only way a
// later pass could accept it. The position cursor wraps where the scan would start its next pass.
std::vector<std::string> close_affected_names(const DefinedNameTable& defined_names,
                                              std::vector<std::string> affected) {
  const DefinedNameTable::BodyReadScope reading(defined_names);
#ifndef NDEBUG
  const bool scan_check = defined_names.size() <= kScanCheckEntries;
  const std::vector<std::string> expected =
      scan_check ? close_affected_names_by_scan(defined_names, affected) : std::vector<std::string>{};
#endif
  std::set<std::uint32_t> pending;
  const auto post = [&](std::string_view name) {
    for (const std::uint32_t position : defined_names.mentioning(name, &eval::parse_name_body, &list_name_mentions)) {
      pending.insert(position);
    }
  };
  for (const std::string& name : affected) {
    post(name);
  }
  std::uint32_t cursor = 0;
  while (!pending.empty()) {
    auto next = pending.lower_bound(cursor);
    if (next == pending.end()) {
      next = pending.begin();
    }
    const std::uint32_t position = *next;
    pending.erase(next);
    cursor = position + 1U;
    const DefinedName& entry = defined_names.entries()[position];
    if (contains_affected_name(affected, entry.name)) {
      continue;
    }
    const parser::AstNode* root = defined_names.parsed_body(entry, &eval::parse_name_body);
    if (root != nullptr && references_any_name(*root, affected)) {
      affected.emplace_back(entry.name);
      post(affected.back());
    }
  }
  assert(!scan_check || affected == expected);
  return affected;
}

namespace {

// Appends to `found` each entry of `locals` that `node` names as a NameRef
// qualified by a spelling resolving to `sheets[sheet_index]`.
void collect_local_name_refs(const parser::AstNode& node, const std::vector<Sheet>& sheets, std::size_t sheet_index,
                             const std::vector<std::string>& locals, std::vector<std::string>& found) {
  if (node.kind() == parser::NodeKind::NameRef) {
    const std::string_view qualifier = node.as_name_sheet();
    if (qualifier.empty() || detail::find_sheet_index(sheets, qualifier) != sheet_index) {
      return;
    }
    const std::size_t local = sheet_names::resolve(locals, node.as_name());
    if (local != sheet_names::kNotFound && std::find(found.begin(), found.end(), locals[local]) == found.end()) {
      found.push_back(locals[local]);
    }
    return;
  }
  parser::any_child_node(node, [&](const parser::AstNode& child) {
    collect_local_name_refs(child, sheets, sheet_index, locals, found);
    return false;
  });
}

}  // namespace

std::vector<std::string> referenced_local_names_of_removed_sheet(const std::vector<Sheet>& sheets,
                                                                 const DefinedNameTable& name_table,
                                                                 const std::vector<TableMetadata>& tables,
                                                                 std::size_t removed_index,
                                                                 const std::vector<std::string>& extra_formulas) {
  const std::vector<DefinedName>& defined_names = name_table.entries();
  const std::int32_t removed_id = static_cast<std::int32_t>(removed_index);
  std::vector<std::string> locals;
  for (const DefinedName& entry : defined_names) {
    if (entry.local_sheet_id == removed_id) {
      locals.push_back(entry.name);
    }
  }
  if (locals.empty()) {
    return {};
  }
  std::vector<std::string> referenced;
  Arena arena;
  const DefinedNameTable::BodyReadScope reading(name_table);
  const auto scan_root = [&](const parser::AstNode* root) {
    if (root != nullptr) {
      collect_local_name_refs(*root, sheets, removed_index, locals, referenced);
    }
  };
  const auto scan_body = [&](const DefinedName& entry) {
    scan_root(name_table.parsed_body(entry, &eval::parse_name_body));
  };
  const auto scan = [&](std::string_view text) { scan_root(parse_stored_formula(text, arena)); };

  for (std::size_t sheet_idx = 0; sheet_idx < sheets.size(); ++sheet_idx) {
    if (sheet_idx == removed_index) {
      continue;
    }
    const Sheet& sheet = sheets[sheet_idx];
    for (const auto& [row, cells] : sheet.rows()) {
      for (const auto& [col, cell] : cells) {
        scan_root(cell_formula_root(cell, arena));
      }
    }
    for (const cf::ConditionalFormat& conditional_format : sheet.conditional_formats()) {
      for (const cf::CFRule& rule : conditional_format.rules) {
        cf::for_each_rule_formula(rule, scan);
      }
    }
    for (const DataValidation& validation : sheet.validations()) {
      scan(validation.formula1);
      scan(validation.formula2);
    }
  }
  for (const DefinedName& entry : defined_names) {
    if (entry.local_sheet_id != removed_id) {
      scan_body(entry);
    }
  }
  for (const TableMetadata& table : tables) {
    if (table.sheet_index == removed_index) {
      continue;
    }
    for (const TableColumn& column : table.columns) {
      scan(column.calculated_column_formula);
    }
  }
  for (const std::string& text : extra_formulas) {
    scan(text);
  }

  // A promoted name keeps its body, so the locals that body reaches survive too.
  const auto has_book_namesake = [&](std::string_view name) { return detail::has_book_namesake(name_table, name); };
  for (std::size_t i = 0; i < referenced.size(); ++i) {
    const std::string name = referenced[i];
    if (has_book_namesake(name)) {
      continue;
    }
    for (const DefinedName& entry : defined_names) {
      if (entry.local_sheet_id == removed_id && entry.name == name) {
        scan_body(entry);
      }
    }
  }
  return referenced;
}

namespace {

// Closure of defined names whose resolved value can change when
// `changed_name` is added, retargeted, or removed: `changed_name` itself,
// plus every other defined name whose own formula references it
// (transitively). The caller below reparses only the formula cells that
// mention one of them.
std::vector<std::string> collect_affected_names(const DefinedNameTable& defined_names, std::string_view changed_name) {
  return close_affected_names(defined_names, {std::string(changed_name)});
}

// Seeds the same reverse-alias closure from every defined name whose parsed
// body satisfies `mentions`. Direct references are handled separately; these
// seeds cover formulas that reach the target only through a name.
template <typename Mentions>
std::vector<std::string> collect_affected_names_whose_body(const DefinedNameTable& defined_names, Mentions mentions) {
  std::vector<std::string> affected;
  {
    const DefinedNameTable::BodyReadScope reading(defined_names);
    for (const DefinedName& entry : defined_names.entries()) {
      const parser::AstNode* root = defined_names.parsed_body(entry, &eval::parse_name_body);
      if (root != nullptr && mentions(*root) && !contains_affected_name(affected, entry.name)) {
        affected.emplace_back(entry.name);
      }
    }
  }
  return close_affected_names(defined_names, std::move(affected));
}

std::vector<std::string> collect_affected_names_referencing_sheet(const DefinedNameTable& defined_names,
                                                                  std::string_view changed_sheet) {
  const std::vector<std::string> sheet_candidates{std::string(changed_sheet)};
  return collect_affected_names_whose_body(
      defined_names, [&](const parser::AstNode& root) { return references_any_sheet(root, sheet_candidates); });
}

}  // namespace

void reindex_formulas_referencing_any_name(std::vector<Sheet>& sheets, const eval::RecalcEngine::LockedMutator& mutator,
                                           const Workbook& workbook, const std::vector<std::string>& names) {
  Arena cycle_arena;
  TakenCycleState cycle_state = take_cycle_state(sheets, mutator, workbook, cycle_arena);
  Arena parser_arena;
  for (std::size_t sheet_idx = 0; sheet_idx < sheets.size(); ++sheet_idx) {
    Sheet& sheet = sheets[sheet_idx];
    for (const auto& [row, col] : formula_cells_maybe_referencing(sheet, names, false)) {
      const Cell* cell = sheet.cell_at(row, col);
      if (cell == nullptr || cell->formula_text.empty()) {
        continue;
      }
      const parser::AstNode* root = cell_formula_root(*cell, parser_arena);
      if (root != nullptr && references_any_name(*root, names)) {
        reindex_formula_cell(sheet_idx, row, col, *root, mutator, workbook);
      }
    }
  }
  restore_cycle_state(sheets, mutator, std::move(cycle_state));
}

void reindex_formulas_referencing_name(std::vector<Sheet>& sheets, const eval::RecalcEngine::LockedMutator& mutator,
                                       const Workbook& workbook, std::string_view changed_name) {
  reindex_formulas_referencing_any_name(sheets, mutator, workbook,
                                        collect_affected_names(workbook.defined_name_table(), changed_name));
}

void reindex_formulas_referencing_sheet(std::vector<Sheet>& sheets, const eval::RecalcEngine::LockedMutator& mutator,
                                        const Workbook& workbook, std::string_view changed_sheet) {
  const std::vector<std::string> sheet_candidates{std::string(changed_sheet)};
  const std::vector<std::string> affected_names =
      collect_affected_names_referencing_sheet(workbook.defined_name_table(), changed_sheet);
  reindex_formulas_if(sheets, mutator, workbook, [&](const parser::AstNode& root) {
    return references_any_sheet(root, sheet_candidates) || references_any_name(root, affected_names);
  });
}

/// Body of `Workbook::mark_row_visibility_dependents_dirty`; the caller
/// holds the engine mutex.
void mark_row_visibility_dependents_dirty_locked(const std::vector<Sheet>& sheets,
                                                 const eval::RecalcEngine::LockedMutator& mutator,
                                                 const DefinedNameTable& defined_names) {
  const auto visibility_sensitive = [](std::string_view formula) {
    return strings::case_insensitive_contains(formula, "SUBTOTAL") ||
           strings::case_insensitive_contains(formula, "AGGREGATE");
  };
  std::vector<std::string> affected_names;
  for (const DefinedName& name : defined_names.entries()) {
    if (visibility_sensitive(name.formula)) {
      affected_names.push_back(name.name);
    }
  }
  if (!affected_names.empty()) {
    affected_names = close_affected_names(defined_names, std::move(affected_names));
  }
  Arena parser_arena;
  for (std::size_t sheet_idx = 0; sheet_idx < sheets.size(); ++sheet_idx) {
    const Sheet& sheet = sheets[sheet_idx];
    for (const auto& [row, cells] : sheet.rows()) {
      for (const auto& [col, cell] : cells) {
        if (cell.formula_text.empty()) {
          continue;
        }
        // A call must spell its name, so text scans miss nothing; a string literal costs a spare dirty mark.
        // The scan folds ASCII case only, so a non-ASCII or control byte on either side defers to the parse.
        bool affected = visibility_sensitive(cell.formula_text);
        const std::string_view text = cell.formula_text;
        if (!affected && !affected_names.empty()) {
          const auto ascii = [](std::string_view s) {
            return std::all_of(s.begin(), s.end(), [](char c) {
              const auto byte = static_cast<unsigned char>(c);
              return byte >= 0x20U && byte < 0x7FU;
            });
          };
          const bool text_ascii = ascii(text);
          const auto spells_name = [&](const std::string& name) {
            return !text_ascii || !ascii(name) || strings::case_insensitive_contains(text, name);
          };
          if (std::any_of(affected_names.begin(), affected_names.end(), spells_name)) {
            const parser::AstNode* root = cell_formula_root(cell, parser_arena);
            affected = root != nullptr && references_any_name(*root, affected_names);
          }
        }
        if (affected) {
          mutator.mark_dirty(make_node(sheet_idx, row, static_cast<std::uint32_t>(col)));
        }
      }
    }
  }
}

std::vector<eval::CellNodeId> unresolved_table_reference_formula_cells(const std::vector<Sheet>& sheets,
                                                                       const Workbook& workbook,
                                                                       const std::vector<std::string>& table_names) {
  std::vector<eval::CellNodeId> cells;
  if (table_names.empty()) {
    return cells;
  }
  const std::vector<std::string> affected_names = collect_affected_names_whose_body(
      workbook.defined_name_table(),
      [&](const parser::AstNode& root) { return references_unresolved_table(root, workbook, table_names); });
  Arena parser_arena;
  for (std::size_t sheet_idx = 0; sheet_idx < sheets.size(); ++sheet_idx) {
    const Sheet& sheet = sheets[sheet_idx];
    for (const auto& [row, row_cells] : sheet.rows()) {
      for (const auto& [col, cell] : row_cells) {
        if (cell.formula_text.empty()) {
          continue;
        }
        const parser::AstNode* root = cell_formula_root(cell, parser_arena);
        if (root != nullptr &&
            (references_unresolved_table(*root, workbook, table_names) || references_any_name(*root, affected_names))) {
          cells.push_back(make_node(sheet_idx, row, static_cast<std::uint32_t>(col)));
        }
      }
    }
  }
  return cells;
}

// Re-registers formulas that name one of `table_names`; a spelling-only
// change leaves existing dependencies intact and rebinds only newly resolved
// formulas.
void reindex_formulas_referencing_table(std::vector<Sheet>& sheets, const eval::RecalcEngine::LockedMutator& mutator,
                                        const Workbook& workbook, const std::vector<std::string>& table_names,
                                        FormulaRebind rebind, const std::vector<eval::CellNodeId>* newly_resolved) {
  if (rebind == FormulaRebind::kRebind) {
    // A name whose body reaches the table pins its rectangle into its readers' dependencies too.
    const std::vector<std::string> affected_names = collect_affected_names_whose_body(
        workbook.defined_name_table(),
        [&](const parser::AstNode& root) { return references_any_table(root, table_names); });
    reindex_formulas_if(sheets, mutator, workbook, [&](const parser::AstNode& root) {
      return references_any_table(root, table_names) || references_any_name(root, affected_names);
    });
    return;
  }

  std::vector<eval::CellNodeId> rebind_cells;
  if (newly_resolved != nullptr) {
    rebind_cells = *newly_resolved;
  }
  eval::sort_unique_cell_ids(rebind_cells);
#ifndef NDEBUG
  const std::unordered_set<eval::CellNodeId, eval::CellNodeIdHash> rebind_set(rebind_cells.begin(), rebind_cells.end());
  Arena parser_arena;
  for (std::size_t sheet_idx = 0; sheet_idx < sheets.size(); ++sheet_idx) {
    const Sheet& sheet = sheets[sheet_idx];
    for (const auto& [row, cells] : sheet.rows()) {
      for (const auto& [col, cell] : cells) {
        if (cell.formula_text.empty()) {
          continue;
        }
        const parser::AstNode* root = cell_formula_root(cell, parser_arena);
        if (root == nullptr || !references_any_table(*root, table_names)) {
          continue;
        }
        const eval::CellNodeId node = make_node(sheet_idx, row, static_cast<std::uint32_t>(col));
        if (rebind_set.find(node) != rebind_set.end()) {
          continue;
        }
        const eval::ExtractedDeps current = eval::extract_deps(*root, node, workbook);
        const eval::ExtractedDeps registered = mutator.registered_static_dependencies(node);
        assert(static_dependencies_equal(current, registered));
      }
    }
  }
#endif
  reindex_formula_cells(sheets, mutator, workbook, rebind_cells);
}

// Builds a CellNodeId for a workbook-relative coordinate. `sheet_index` is
// below `sheet_count()`, which every append path bounds by
// `Workbook::kMaxSheets`, so the narrowing to the dep graph's 16-bit sheet
// id is lossless.
eval::CellNodeId make_node(std::size_t sheet_index, std::uint32_t row, std::uint32_t col) {
  return eval::CellNodeId{static_cast<std::uint16_t>(sheet_index), row, col};
}

void mark_all_formulas_dirty_locked(const std::vector<Sheet>& sheets,
                                    const eval::RecalcEngine::LockedMutator& mutator) {
  for (std::size_t sheet_idx = 0; sheet_idx < sheets.size(); ++sheet_idx) {
    for (const auto& [row, cells] : sheets[sheet_idx].rows()) {
      for (const auto& [col, cell] : cells) {
        if (cell.formula_text.empty()) {
          continue;
        }
        mutator.mark_dirty(make_node(sheet_idx, row, col));
      }
    }
  }
}

void sync_table_spill_barriers_locked(std::vector<Sheet>& sheets, const eval::RecalcEngine::LockedMutator& mutator,
                                      const std::vector<TableMetadata>& tables) {
  std::vector<std::vector<MergeRange>> per_sheet(sheets.size());
  for (const TableMetadata& table : tables) {
    const std::optional<MergeRange> rect = parse_a1_rectangle(table.ref);
    if (rect && table.sheet_index < sheets.size()) {
      per_sheet[table.sheet_index].push_back(normalized(*rect));
    }
  }
  for (std::size_t sheet_idx = 0; sheet_idx < sheets.size(); ++sheet_idx) {
    Sheet& sheet = sheets[sheet_idx];
    std::vector<MergeRange> touched = per_sheet[sheet_idx];
    const std::vector<MergeRange> before = sheet.set_table_spill_barriers(std::move(per_sheet[sheet_idx]));
    if (before == touched) {
      continue;
    }
    touched.insert(touched.end(), before.begin(), before.end());
    for (const MergeRange& rect : touched) {
      const std::uint32_t rows = rect.last_row - rect.first_row + 1U;
      const std::uint32_t cols = rect.last_col - rect.first_col + 1U;
      for (const auto query :
           {&Sheet::blocked_spill_anchors_intersecting, &Sheet::committed_spill_anchors_intersecting}) {
        for (const CellAddress anchor : (sheet.*query)(rect.first_row, rect.first_col, rows, cols)) {
          mutator.mark_dirty(make_node(sheet_idx, anchor.row, anchor.col));
        }
      }
    }
  }
}

}  // namespace formulon
