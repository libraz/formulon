//
// Row and column insert/delete for `Workbook`: the formula rewrite and
// dependency-graph re-keying around `Sheet`'s cell-store shift, plus the
// spill, AutoFilter and defined-name bookkeeping that follows it.

#include <algorithm>
#include <array>
#include <cassert>
#include <cstddef>
#include <cstdint>
#include <memory>
#include <mutex>
#include <optional>
#include <string>
#include <string_view>
#include <tuple>
#include <unordered_map>
#include <unordered_set>
#include <utility>
#include <vector>

#include "auto_filter.h"
#include "chart/chart_ref.h"
#include "defined_name.h"
#include "defined_name_table.h"
#include "drawing/drawing_edit.h"
#include "drawing/drawing_geometry.h"
#include "drawing/slicer_edit.h"
#include "eval/builtin_names.h"
#include "eval/defined_name_resolve.h"
#include "eval/dep_extractor.h"
#include "eval/dep_graph.h"
#include "eval/eval_profile_scope.h"
#include "eval/host_tokens.h"
#include "eval/recalc_engine.h"
#include "eval/structural_edit_shape.h"
#include "io/auto_filter_xml.h"
#include "io/ooxml/package_validator.h"
#include "io/ooxml/part_dom.h"
#include "io/ooxml/part_graph.h"
#include "io/ooxml_defs.h"
#include "io/vml_anchor_edit.h"
#include "io/worksheet_child_refs.h"
#include "io/xlsb/drawing_record.h"
#include "new_workbook_defaults.h"
#include "parser/ast.h"
#include "parser/ast_format.h"
#include "parser/ast_shift.h"
#include "parser/ref_transforms.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_source.h"
#include "pivot/pivot_table.h"
#include "sheet.h"
#include "sheet_metadata.h"
#include "sheet_name.h"
#include "sheet_passthrough.h"
#include "table.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/formula_text.h"
#include "utils/index_sort.h"
#include "utils/status_macros.h"
#include "utils/strings.h"
#include "workbook.h"
#include "workbook_formula_index.h"
#include "workbook_internal.h"
#include "workbook_ref_rewrite.h"
#include "workbook_row_col_cf_dv.h"
#include "workbook_sheet_mutation.h"
#include "workbook_table_loss.h"

namespace formulon {

namespace {

// @size-budget: 11 KB
// Whole row/column edits' table, data-table and pivot checks; Insert/Delete Cells band edits are budgeted at
// `Workbook::insert_cells`.
std::vector<TableLoss> table_losses(const std::vector<TableMetadata>& tables, std::size_t sheet_index,
                                    const StructuralEdit& edit) {
  std::vector<TableLoss> losses;
  if (!edit.is_delete) {
    return losses;
  }
  const std::uint64_t end = edit.end();
  for (const TableMetadata& table : tables) {
    const std::optional<MergeRange> ref = detail::table_rect_on_sheet(table, sheet_index);
    // A band edit reaches only a table its band covers.
    if (!ref.has_value() || (edit.band.has_value() && band_fit(*ref, edit) != BandFit::kInside)) {
      continue;
    }
    const std::uint32_t first = edit.row_axis ? ref->first_row : ref->first_col;
    const std::uint32_t last = edit.row_axis ? ref->last_row : ref->last_col;
    if (end <= first || edit.index > last) {
      continue;
    }
    TableLoss loss{table.name, table.display_name, edit.index <= first && end > last, {}, {}};
    if (!loss.whole && !edit.row_axis) {
      const std::uint64_t stop = std::min<std::uint64_t>(end, last + 1ULL);
      for (std::uint64_t col = std::max(edit.index, first); col < stop; ++col) {
        const auto offset = static_cast<std::size_t>(col - first);
        if (offset < table.columns.size()) {
          loss.columns.push_back(table.columns[offset].name);
        }
      }
      if (!loss.columns.empty()) {
        for (const TableColumn& column : table.columns) {
          loss.all_columns.push_back(column.name);
        }
      }
    }
    if (loss.whole || !loss.columns.empty()) {
      losses.push_back(std::move(loss));
    }
  }
  return losses;
}

// One formula cell the edit moves, rewrites or removes.
struct FormulaUpdate {
  Sheet* sheet = nullptr;
  eval::CellNodeId old_node;
  eval::CellNodeId new_node;
  bool dropped = false;
  bool text_changed = false;
  std::string formula;
  eval::HostTouchSet host_touches;
};

// The formula side of a row/col edit, at pre-edit keys: what moves or changes text, which formulas register again
// because their references do not all move by the cell rule (`references_translate`; an opaque formula always
// does), which had their text rewritten, and which the edit recalculates: those on the edited sheet, rewritten
// ones, those whose static references name it, and those lying between two of the latter (`for_each_bracketed`).
// Readers through one name or table bracket too (`bracketed_by_object_readers`); a formula in scope only as rewritten
// brackets nothing.
struct RowColFormulas {
  std::vector<FormulaUpdate> updates;
  std::vector<eval::CellNodeId> reregister;
  std::vector<eval::CellNodeId> rewritten;
  std::vector<eval::CellNodeId> scope;
};

// Two formulas reading the edited sheet, both by static references or both through one name or table, at most this
// many cells apart in a column or row of another sheet carry the formulas between them into the edit's
// recalculation; on Mac Excel 365 three apart does and four apart does not.
constexpr std::uint32_t kBracketSpan = 3;

std::uint64_t cell_key(std::uint32_t row, std::uint32_t col) {
  return (static_cast<std::uint64_t>(row) << 32U) | col;
}

// Calls `fn(row, col, before, after)` for every cell strictly between two of `readers` (sorted `cell_key`s of formulas
// reading the edited sheet the same way) at most `kBracketSpan` apart in a row or a column. `before` and `after` index
// the nearest reader on each side, so the cell itself is never one of `readers`. Linear in `readers`.
template <typename Fn>
void for_each_bracketed(const std::vector<std::uint64_t>& readers, Fn fn) {
  constexpr std::uint64_t kRowStep = std::uint64_t{1} << 32U;
  const auto visit = [&](std::size_t before, std::size_t after, std::uint32_t distance, std::uint64_t step) {
    for (std::uint32_t d = 1; d < distance; ++d) {
      const std::uint64_t key = readers[before] + d * step;
      fn(static_cast<std::uint32_t>(key >> 32U), static_cast<std::uint32_t>(key), before, after);
    }
  };
  // below[d - 1] is the first reader not before the cell d rows under the current one; it only moves forward.
  std::array<std::size_t, kBracketSpan> below{};
  for (std::size_t i = 0; i < readers.size(); ++i) {
    if (i + 1 < readers.size() && readers[i + 1] - readers[i] <= kBracketSpan) {
      visit(i, i + 1, static_cast<std::uint32_t>(readers[i + 1] - readers[i]), 1);
    }
    for (std::uint32_t d = 1; d <= kBracketSpan; ++d) {
      const std::uint64_t key = readers[i] + d * kRowStep;
      std::size_t& at = below[d - 1];
      while (at < readers.size() && readers[at] < key) {
        ++at;
      }
      if (at < readers.size() && readers[at] == key) {
        visit(i, at, d, kRowStep);
        break;
      }
    }
  }
}

bool holds_formula(const Sheet& sheet, std::uint32_t row, std::uint32_t col) {
  const Cell* cell = sheet.cell_at(row, col);
  return cell != nullptr && !cell->formula_text.empty();
}

// Walks every formula cell in `sheets`, applying the edit's reference transform. The transform is rebuilt per
// sheet so its `local_means_target` flag tracks whether the sheet's unqualified references point at the target.
// Nothing is written: the texts land in `apply_row_col_texts` once the engine has been re-keyed.
RowColFormulas collect_row_col_formulas(std::vector<Sheet>& sheets, const Workbook& workbook,
                                        std::string_view target_sheet, std::size_t target_index,
                                        const StructuralEdit& edit, const std::vector<TableLoss>& table_losses,
                                        const sheet_names::NameList* table_list) {
  RowColFormulas out;
  Arena parser_arena;
  const sheet_names::NameList sheet_list = detail::sheet_name_list(sheets);
  std::vector<std::uint64_t> readers;
  for (std::size_t sheet_idx = 0; sheet_idx < sheets.size(); ++sheet_idx) {
    Sheet& sheet = sheets[sheet_idx];
    const bool local_means_target = sheet_names::equal(sheet.name(), target_sheet);
    readers.clear();
    const parser::RowColShiftTransform shift =
        detail::shift_transform(target_sheet, edit, local_means_target, &sheet_list);
    const TableLossTransform transform(shift, table_losses, table_list);

    for (const auto& [row, cells] : sheet.rows()) {
      for (const auto& [col, cell] : cells) {
        if (cell.formula_text.empty()) {
          continue;
        }
        // An opaque formula still moves with its cell.
        std::uint32_t new_row = row;
        std::uint32_t new_col = static_cast<std::uint32_t>(col);
        const bool dropped = local_means_target && !shift_cell(edit, new_row, new_col);
        const bool cell_moves = (new_row != row) || (new_col != static_cast<std::uint32_t>(col));
        const eval::CellNodeId old_node = make_node(sheet_idx, row, static_cast<std::uint32_t>(col));

        const std::string_view body = strip_formula_prefix(cell.formula_text);
        const bool had_equals = body.size() != cell.formula_text.size();
        bool ast_changed = false;
        bool translates = false;
        bool names_target = false;
        std::string rewritten;
        parser_arena.reset();
        if (!body.empty()) {
          if (const parser::AstNode* root = cell_formula_root(cell, parser_arena); root != nullptr) {
            translates = dropped || eval::references_translate(*root, old_node.sheet_id, target_index, edit, workbook);
            names_target =
                !local_means_target && eval::references_sheet(*root, old_node.sheet_id, target_index, workbook);
            const parser::AstNode* shifted = parser::shift_refs(*root, parser_arena, transform);
            ast_changed = (shifted != nullptr && shifted != root);
            if (ast_changed) {
              if (had_equals) {
                rewritten.push_back('=');
              }
              rewritten.append(parser::format_formula(*shifted));
            }
          }
        }
        if (!dropped && !translates) {
          out.reregister.push_back(old_node);
        }
        if (!dropped && (local_means_target || ast_changed || names_target)) {
          out.scope.push_back(old_node);
        }
        if (names_target) {
          readers.push_back(cell_key(row, static_cast<std::uint32_t>(col)));
        }
        if (!ast_changed && !cell_moves && !dropped) {
          continue;
        }
        if (ast_changed && !dropped) {
          out.rewritten.push_back(old_node);
        }
        const eval::CellNodeId new_node = make_node(sheet_idx, new_row, new_col);
        if (!ast_changed) {
          rewritten = cell.formula_text;
        }
        eval::HostTouchSet host_touches;
        if (!dropped && old_node != new_node) {
          host_touches = workbook.host_tokens().capture_touches(old_node);
        }
        out.updates.push_back(FormulaUpdate{&sheet, old_node, new_node, dropped, ast_changed, std::move(rewritten),
                                            std::move(host_touches)});
      }
    }
    sort_ascending(readers);
    for_each_bracketed(readers, [&](std::uint32_t row, std::uint32_t col, std::size_t, std::size_t) {
      if (holds_formula(sheet, row, col)) {
        out.scope.push_back(make_node(sheet_idx, row, col));
      }
    });
  }
  return out;
}

// Writes the rewritten texts at their pre-edit coordinates; the physical move carries them. A rewritten text is
// parsed once and its tree stays with the cell, within the kept-tree budget.
void apply_row_col_texts(std::vector<FormulaUpdate>& updates, const Workbook& workbook) {
  const FormulaTree::Ledger& ledger = workbook.kept_tree_ledger();
  for (FormulaUpdate& update : updates) {
    if (update.dropped || !update.text_changed) {
      continue;
    }
    rewrite_cell_formula_text(*update.sheet, update.old_node.row, update.old_node.col, std::move(update.formula),
                              ledger);
  }
}

// Registers the formulas at `cells` against the post-edit workbook; a cell without a parsed formula is skipped.
void register_formula_cells(const std::vector<eval::CellNodeId>& cells, std::vector<Sheet>& sheets,
                            const eval::RecalcEngine::LockedMutator& mutator, const Workbook& workbook) {
  Arena parser_arena;
  for (const eval::CellNodeId cell : cells) {
    if (cell.sheet_id >= sheets.size()) {
      continue;
    }
    const Cell* formula_cell = sheets[cell.sheet_id].cell_at(cell.row, cell.col);
    if (formula_cell == nullptr || formula_cell->formula_text.empty()) {
      continue;
    }
    parser_arena.reset();
    if (const parser::AstNode* root = cell_formula_root(*formula_cell, parser_arena); root != nullptr) {
      mutator.register_formula(cell, *root, workbook);
    }
  }
}

// Re-register the owners of Ref3D spans after the target sheet's cell store
// has completed its physical move. Their shared inner coordinates intentionally
// remain unchanged, so the ordinary AST rewrite cannot wake them. The owner
// snapshot is taken before rewrite/unregister; map only owners that survive
// the edit, then parse the final formula text against the final workbook
// coordinates so defined-name and nested-Lambda expansion follows the same
// extractor path as ordinary registration.
void reregister_three_d_span_owners_after_row_col_edit(const std::vector<eval::CellNodeId>& owners,
                                                       std::vector<Sheet>& sheets,
                                                       const eval::RecalcEngine::LockedMutator& mutator,
                                                       const Workbook& workbook, std::size_t edited_sheet_index,
                                                       const StructuralEdit& edit) {
  Arena parser_arena;
  for (const eval::CellNodeId owner : owners) {
    eval::CellNodeId mapped = owner;
    if (owner.sheet_id == edited_sheet_index && !shift_cell(edit, mapped.row, mapped.col)) {
      continue;
    }
    if (mapped.sheet_id >= sheets.size()) {
      continue;
    }
    const Cell* formula_cell = sheets[mapped.sheet_id].cell_at(mapped.row, mapped.col);
    if (formula_cell == nullptr || formula_cell->formula_text.empty()) {
      continue;
    }
    parser_arena.reset();
    const parser::AstNode* root = cell_formula_root(*formula_cell, parser_arena);
    if (root == nullptr) {
      continue;
    }
    mutator.register_formula(mapped, *root, workbook);
    mutator.mark_dirty(mapped);
  }
}

std::vector<BlockedSpillFootprint> remap_blocked_spill_footprints(const std::vector<BlockedSpillFootprint>& footprints,
                                                                  const StructuralEdit& edit) {
  std::vector<BlockedSpillFootprint> mapped = footprints;
  move_and_compact(mapped, [&edit](BlockedSpillFootprint& footprint) {
    return shift_cell(edit, footprint.anchor_row, footprint.anchor_col);
  });
  return mapped;
}

// The error details of `details` at their cells' coordinates after `edit`; a deleted cell's detail is dropped.
std::vector<std::pair<CellAddress, CellErrorDetail>> remap_error_details(
    const std::vector<std::pair<CellAddress, CellErrorDetail>>& details, const StructuralEdit& edit) {
  std::vector<std::pair<CellAddress, CellErrorDetail>> mapped = details;
  move_and_compact(mapped, [&edit](std::pair<CellAddress, CellErrorDetail>& detail) {
    return shift_cell(edit, detail.first.row, detail.first.col);
  });
  return mapped;
}

// The entries [first, last) of `table`'s columns that the column delete `edit` takes from its range `before`.
std::pair<std::size_t, std::size_t> deleted_table_columns(const TableMetadata& table, const MergeRange& before,
                                                          const StructuralEdit& edit) {
  const std::uint64_t lo = std::max<std::uint64_t>(edit.index, before.first_col);
  const std::uint64_t hi = std::min<std::uint64_t>(edit.end(), before.last_col + 1ULL);
  const std::size_t size = table.columns.size();
  if (lo >= hi || lo - before.first_col >= size) {
    return {0U, 0U};
  }
  return {static_cast<std::size_t>(lo - before.first_col),
          static_cast<std::size_t>(std::min<std::uint64_t>(hi - before.first_col, size))};
}

// Gives a table the column entries its rewritten `ref` spans: a column delete
// removes the deleted columns' entries, and an insert inside the table adds
// entries named from their left neighbour (`detail::add_table_columns_locked`).
// `before` is the table's extent before the edit.
void update_table_columns(TableMetadata& table, const MergeRange& before, const MergeRange& after, Sheet& sheet,
                          std::size_t sheet_index, const eval::RecalcEngine::LockedMutator& mutator,
                          const StructuralEdit& edit, std::string_view column_word) {
  if (edit.is_delete) {
    const auto [first, last] = deleted_table_columns(table, before, edit);
    table.columns.erase(table.columns.begin() + static_cast<std::ptrdiff_t>(first),
                        table.columns.begin() + static_cast<std::ptrdiff_t>(last));
    return;
  }
  if (edit.index <= before.first_col || edit.index > before.last_col) {
    return;
  }
  detail::add_table_columns_locked(table, edit.index - before.first_col, edit.count, after, sheet, sheet_index, mutator,
                                   column_word);
}

// A row delete taking a table's first data row, whole sheet rows or cells shifted up across the table's width,
// moves its calculated columns' anchor to the first data row that survives, so the reference rewrite lands each
// formula on the new first data row as Excel stores it.
void rebase_calculated_columns_for_row_delete(std::vector<TableMetadata>& tables, std::size_t sheet_index,
                                              const StructuralEdit& edit, Workbook::PrefixFilter strips_prefix) {
  if (!edit.row_axis || !edit.is_delete) {
    return;
  }
  for (TableMetadata& table : tables) {
    const std::optional<MergeRange> rect = detail::table_rect_on_sheet(table, sheet_index);
    if (!rect.has_value() || (edit.band.has_value() && band_fit(*rect, edit) != BandFit::kInside)) {
      continue;
    }
    const std::uint64_t anchor = static_cast<std::uint64_t>(rect->first_row) + (table.header_row ? 1U : 0U);
    const std::uint64_t last_data = static_cast<std::uint64_t>(rect->last_row) - (table.totals_row ? 1U : 0U);
    if (edit.index <= anchor && anchor < edit.end() && edit.end() <= last_data) {
      detail::shift_calculated_column_anchor(table, static_cast<std::int32_t>(edit.end() - anchor), strips_prefix);
    }
  }
}

// Brings the tables on the edited sheet in line with the `ref` their rewrite
// gave them: column entries follow a column edit inside the table, the sort
// state moves the way a worksheet one does, a row delete taking the totals row
// turns it off and clears its settings, and a table whose whole extent was
// deleted goes. A row insert that grew a table fills its calculated columns
// into the inserted data rows. `refs_before` holds each table's `ref` before
// the edit, by index. Returns the names of every table whose extent changed,
// for the re-index of the structured references that resolve through it.
// `formulas_before` holds the calculated columns' formulas of a table that
// takes the inserted rows in at its first data row, by index, else nothing.
std::vector<std::string> update_tables_for_row_col_edit(const Workbook& wb, std::vector<TableMetadata>& tables,
                                                        Sheet& sheet, std::size_t sheet_index,
                                                        const std::vector<std::string>& refs_before,
                                                        const std::vector<std::vector<std::string>>& formulas_before,
                                                        const eval::RecalcEngine::LockedMutator& mutator,
                                                        const StructuralEdit& edit, std::string_view column_word) {
  struct Fill {
    std::size_t table;
    std::uint32_t first_row;
    std::uint32_t last_row;
  };
  std::vector<Fill> fills;
  std::vector<std::string> changed;
  std::vector<TableMetadata> retained;
  retained.reserve(tables.size());
  for (std::size_t i = 0; i < tables.size(); ++i) {
    TableMetadata& table = tables[i];
    if (table.sheet_index != sheet_index || table.ref == refs_before[i]) {
      retained.push_back(std::move(table));
      continue;
    }
    changed.push_back(table.name);
    changed.push_back(table.display_name);
    const std::optional<MergeRange> after = parse_a1_rectangle(table.ref);
    if (!after.has_value()) {
      continue;
    }
    const std::optional<MergeRange> before = parse_a1_rectangle(refs_before[i]);
    // Any change to the range ends the blank placeholder row and the creation shift.
    table.insert_row = false;
    table.insert_row_shift = false;
    // A row delete taking the totals row leaves a table that never showed one. The totals-row toggle shrinks the
    // range before its own delete, so that delete misses the table and never lands here.
    if (before.has_value() && edit.row_axis && edit.is_delete && table.totals_row && before->last_row >= edit.index &&
        before->last_row - edit.index < edit.count) {
      table.totals_row = false;
      table.totals_row_shown = false;
      for (TableColumn& column : table.columns) {
        column.totals_label.clear();
        column.totals_function.clear();
        column.totals_row_formula.clear();
        column.totals_row_formula_array = false;
      }
    }
    if (before.has_value() && !edit.row_axis) {
      update_table_columns(table, *before, *after, sheet, sheet_index, mutator, edit, column_word);
    }
    if (before.has_value() && edit.row_axis && !edit.is_delete && before->first_row == after->first_row &&
        after->last_row > before->last_row) {
      const std::uint64_t first = std::max<std::uint64_t>(edit.index, after->first_row + (table.header_row ? 1U : 0U));
      const std::uint64_t last =
          std::min<std::uint64_t>(edit.index + static_cast<std::uint64_t>(edit.count) - 1U,
                                  static_cast<std::uint64_t>(after->last_row) - (table.totals_row ? 1U : 0U));
      // Rows inserted at the first data row leave the columns' formulas as they are, absolute references too.
      for (std::size_t c = 0; c < formulas_before[i].size() && c < table.columns.size(); ++c) {
        table.columns[c].calculated_column_formula = formulas_before[i][c];
      }
      if (first <= last) {
        fills.push_back(Fill{retained.size(), static_cast<std::uint32_t>(first), static_cast<std::uint32_t>(last)});
      }
    }
    if (!table.sort_state_xml.empty()) {
      WorksheetRawExtensions sort_state{WorksheetRawChild{
          static_cast<std::uint32_t>(worksheet_child::slot_of("sortState")), std::move(table.sort_state_xml)}};
      io::remap_worksheet_children(sort_state, edit);
      table.sort_state_xml = sort_state.empty() ? std::string() : std::move(sort_state.front().xml);
    }
    retained.push_back(std::move(table));
  }
  tables = std::move(retained);
  // Filled once every table is back in place, as structured references resolve through them.
  for (const Fill& fill : fills) {
    detail::fill_calculated_columns_locked(wb, sheet, mutator, tables[fill.table], fill.first_row, fill.last_row, 0U,
                                           tables[fill.table].columns.size() - 1U);
  }
  return changed;
}

// Moves each shared-formula group of `sheet` through `transform` the way a
// table's `ref` moves; a group the edit deletes or leaves non-rectangular goes.
void update_shared_formula_groups(Sheet& sheet, const parser::RefTransform& transform) {
  std::vector<SharedFormulaGroup>& groups = sheet.mutable_shared_formula_groups();
  std::vector<SharedFormulaGroup> kept;
  kept.reserve(groups.size());
  for (const SharedFormulaGroup& group : groups) {
    std::string ref;
    if (!append_a1_rectangle(ref, group.ref)) {
      continue;
    }
    const FormulaRewriteResult result = rewrite_formula(ref, transform);
    const std::optional<MergeRange> moved = result.error ? std::nullopt : parse_a1_rectangle(result.text);
    if (moved.has_value()) {
      kept.push_back(SharedFormulaGroup{*moved});
    }
  }
  groups = std::move(kept);
}

/// Whether a row or column edit on sheet `sheet_index` marks `cache`'s source as edited, as Excel's dataSourceClean
/// shows it: any edit on a range source's sheet, a whole-row or whole-column edit that changes the extent of a
/// defined-name source, and never a table source.
bool EditMarksSourceEdited(const Workbook& wb, const std::vector<Sheet>& sheets, const pivot::PivotCache& cache,
                           std::size_t sheet_index, const StructuralEdit& edit) {
  const pivot::WorksheetSource& source = cache.worksheet_source();
  if (source.name.empty() && !source.sheet.empty()) {
    return detail::find_sheet_index(sheets, source.sheet) == sheet_index;
  }
  if (!source.name.empty() &&
      (edit.band.has_value() || sheet_names::resolve_table(wb.tables(), source.name) != sheet_names::kNotFound)) {
    return false;
  }
  const Expected<pivot::WorksheetSourceRange, Error> range = pivot::resolve_worksheet_source(wb, cache);
  if (!range || range.value().sheet != sheet_index) {
    return false;
  }
  if (source.name.empty()) {
    return true;
  }
  const MergeRange& rect = range.value().rect;
  const std::uint32_t first = edit.row_axis ? rect.first_row : rect.first_col;
  const std::uint32_t last = edit.row_axis ? rect.last_row : rect.last_col;
  // An insert strictly inside the range widens it; a delete meeting it narrows it.
  return edit.is_delete ? edit.index <= last && edit.end() > first : edit.index > first && edit.index <= last;
}

// The retained VML drawing part `rel` points at, or null when `rel` is not an internal VML drawing link.
const PassthroughPart* vml_drawing_part(const Workbook& wb, const UnknownRelationship& rel) {
  return rel.type == io::kRelVmlDrawing && !rel.target_external ? io::ooxml::find_passthrough_part(wb, rel.target)
                                                                : nullptr;
}

// Removes what sheet `sheet_index` keeps of the form controls and OLE objects
// whose drawing anchors a delete removed (`shape_ids`): their worksheet
// entries or `.xlsb` records, their VML shapes, and the relationships and
// parts only they used. A legacy drawing left with no shape and no note goes
// too, with its link.
void remove_cell_objects(Workbook& wb, std::size_t sheet_index, const std::vector<std::uint32_t>& shape_ids) {
  Sheet& sheet = wb.sheet(sheet_index);
  std::vector<std::string> rel_ids = io::remove_worksheet_objects(sheet.mutable_raw_extensions(), shape_ids);
  XlsbSheetTail tail = sheet.xlsb_tail();
  for (std::string& id : io::xlsb::strip_ole_objects(tail.after_hyperlinks, shape_ids)) {
    rel_ids.push_back(std::move(id));
  }
  std::vector<std::string> candidates;
  // Resolves the VML shapes' image ids through the drawing's own relationships.
  std::vector<std::string> preview_targets;
  const auto note_previews = [&](const std::string& vml_path, const std::vector<std::string>& image_ids) {
    const PassthroughPart* rels =
        image_ids.empty() ? nullptr : io::ooxml::find_passthrough_part(wb, io::ooxml::rels_path_for_part(vml_path));
    if (rels == nullptr) {
      return;
    }
    auto parsed = io::ooxml::parse_part_rels(rels->bytes, io::ooxml::dir_of(vml_path));
    for (const io::ooxml::DrawingRel& rel : parsed ? parsed.value() : std::vector<io::ooxml::DrawingRel>{}) {
      if (!rel.external && std::find(image_ids.begin(), image_ids.end(), rel.id) != image_ids.end()) {
        preview_targets.push_back(rel.target);
      }
    }
  };
  const bool has_notes = !sheet.comments().empty() || !sheet.threaded_comments().empty();
  if (!sheet.comment_vml_extra_xml().empty()) {
    std::string shapes = sheet.comment_vml_extra_xml();
    const std::vector<std::string> image_ids = io::remove_vml_shapes(shapes, shape_ids);
    const std::string source = sheet.comment_vml_path();
    note_previews(source, image_ids);
    if (shapes != sheet.comment_vml_extra_xml()) {
      sheet.set_comment_vml_extra_xml(io::vml_has_shapes(shapes) ? std::move(shapes) : std::string());
      sheet.set_comment_vml_path({});
      if (!source.empty()) {
        candidates.push_back(source);
      }
    }
  }
  std::vector<UnknownRelationship> rels = sheet.unknown_relationships();
  for (auto it = rels.begin(); it != rels.end();) {
    const PassthroughPart* part = vml_drawing_part(wb, *it);
    if (part == nullptr) {
      ++it;
      continue;
    }
    std::string vml(part->bytes.begin(), part->bytes.end());
    const std::vector<std::string> image_ids = io::remove_vml_shapes(vml, shape_ids);
    note_previews(it->target, image_ids);
    if (vml.size() == part->bytes.size()) {
      ++it;
    } else if (io::vml_has_shapes(vml) || has_notes) {
      static_cast<void>(wb.replace_passthrough_part(it->target, std::vector<std::uint8_t>(vml.begin(), vml.end())));
      ++it;
    } else {
      io::xlsb::strip_drawing_records(tail.after_hyperlinks, io::xlsb::kBrtLegacyDrawing);
      candidates.push_back(it->target);
      it = rels.erase(it);
    }
  }
  sheet.set_xlsb_tail(std::move(tail));
  for (auto it = rels.begin(); it != rels.end();) {
    const bool named = std::find(rel_ids.begin(), rel_ids.end(), it->id) != rel_ids.end();
    const bool preview = std::find(preview_targets.begin(), preview_targets.end(), it->target) != preview_targets.end();
    if (it->target_external || (!named && !preview)) {
      ++it;
      continue;
    }
    candidates.push_back(it->target);
    it = rels.erase(it);
  }
  sheet.set_unknown_relationships(std::move(rels));
  candidates.insert(candidates.end(), preview_targets.begin(), preview_targets.end());
  io::ooxml::remove_orphans(wb, std::move(candidates));
}

// A band insert at the blank placeholder row of a header-only table pushes the cells below it and leaves the
// table's range as it was, by table id.
std::vector<std::pair<std::uint32_t, std::string>> collect_placeholder_tables(const Workbook& wb,
                                                                              std::size_t sheet_index,
                                                                              const StructuralEdit& edit) {
  std::vector<std::pair<std::uint32_t, std::string>> placeholders;
  if (!edit.is_delete && edit.row_axis && edit.band.has_value()) {
    for (const TableMetadata& table : wb.tables()) {
      const std::optional<MergeRange> rect = detail::table_rect_on_sheet(table, sheet_index);
      if (rect.has_value() && table.insert_row && table.header_row && !table.totals_row &&
          rect->last_row == rect->first_row + 1U && edit.index == rect->last_row &&
          edit.band->first == rect->first_col && edit.band->last == rect->last_col) {
        placeholders.emplace_back(table.id, table.ref);
      }
    }
  }
  return placeholders;
}

// The pre-edit `ref` recorded for table `id` in `placeholders`, or null.
const std::string* find_placeholder_ref(const std::vector<std::pair<std::uint32_t, std::string>>& placeholders,
                                        std::uint32_t id) {
  for (const auto& [placeholder_id, ref] : placeholders) {
    if (placeholder_id == id) {
      return &ref;
    }
  }
  return nullptr;
}

// Moves the legacy VML shapes of form controls and OLE objects on `target` by the same rule as the edit.
void remap_vml_shape_anchors(Workbook& wb, Sheet& target, const StructuralEdit& edit) {
  // The legacy VML shapes of form controls and OLE objects move by the same
  // rule. Shapes the sheet models are written afresh once moved; a drawing it
  // only retains (an `.xlsb` one the reader could not take apart) is rewritten in place.
  std::optional<Geometry> geo;
  const auto offset_pt = [&](bool row_axis, std::uint32_t line) {
    if (!geo) {
      geo.emplace(wb, target);
    }
    return static_cast<double>(geo->offset(row_axis, line)) / static_cast<double>(kEmuPerPoint);
  };
  if (!target.comment_vml_extra_xml().empty()) {
    std::string vml_shapes = target.comment_vml_extra_xml();
    if (io::remap_vml_anchors(vml_shapes, edit, offset_pt)) {
      target.set_comment_vml_extra_xml(std::move(vml_shapes));
      target.set_comment_vml_path({});
    }
  } else {
    for (const UnknownRelationship& rel : target.unknown_relationships()) {
      const PassthroughPart* part = vml_drawing_part(wb, rel);
      if (part == nullptr) {
        continue;
      }
      std::string vml(part->bytes.begin(), part->bytes.end());
      if (io::remap_vml_anchors(vml, edit, offset_pt)) {
        static_cast<void>(wb.replace_passthrough_part(rel.target, std::vector<std::uint8_t>(vml.begin(), vml.end())));
      }
    }
  }
}

// The name of every pivot table of `sheet`.
std::vector<std::string> pivot_names(const Sheet& sheet) {
  std::vector<std::string> names;
  for (const std::unique_ptr<pivot::PivotTable>& table : sheet.pivot_tables()) {
    if (table != nullptr) {
      names.push_back(table->name());
    }
  }
  return names;
}

// Moves the cells and the line geometry of `target` through `edit`, with what hangs off them: extension ranges,
// drawing anchors, form controls, OLE objects and slicers.
void apply_physical_move(Workbook& wb, Sheet& target, DefinedNameTable& defined_names, std::size_t sheet_index,
                         const StructuralEdit& edit, bool& names_changed) {
  const std::uint32_t origin = edit.index;
  const std::uint32_t count = edit.count;
  const std::vector<std::string> pivots_before = pivot_names(target);
  if (edit.band.has_value()) {
    target.edit_cells_in_band(edit);
    shift_retained_extension_ranges(target, edit);
  } else {
    // What the drawing needs of the lines before they move: slicer frame sizes and a deleted span.
    const DrawingLineMeasure drawing_lines =
        measure_drawing_lines(wb, sheet_index, origin, count, edit.is_delete, edit.row_axis);
    if (edit.row_axis) {
      if (edit.is_delete) {
        target.delete_rows(origin, count);
      } else {
        target.insert_rows(origin, count);
      }
    } else if (edit.is_delete) {
      target.delete_cols(origin, count);
    } else {
      target.insert_cols(origin, count);
    }
    // A delete removes a covered form control or OLE object by its worksheet
    // anchor as well as by its drawing frame, so one missing either still goes.
    std::vector<std::uint32_t> removed_objects =
        io::deleted_cell_objects(target.raw_extensions(), edit, drawing_lines.used_across);
    shift_retained_extension_ranges(target, edit);
    const std::vector<std::string> framed_slicers_before = framed_slicers(wb, sheet_index);
    for (const std::uint32_t id :
         shift_drawing_anchors(wb, sheet_index, origin, count, edit.is_delete, edit.row_axis, drawing_lines)) {
      if (std::find(removed_objects.begin(), removed_objects.end(), id) == removed_objects.end()) {
        removed_objects.push_back(id);
      }
    }
    if (!removed_objects.empty()) {
      remove_cell_objects(wb, sheet_index, removed_objects);
    }
    remap_vml_shape_anchors(wb, target, edit);
    // A slicer whose frame the edit deleted goes with its cache; their `Slicer_*` names leave here, under the lock.
    if (erase_slicer_cache_names(defined_names, remove_unframed_slicers(wb, sheet_index, framed_slicers_before))) {
      names_changed = true;
    }
  }
  const std::vector<std::string> pivots_after = pivot_names(target);
  for (const std::string& name : pivots_before) {
    if (std::find(pivots_after.begin(), pivots_after.end(), name) == pivots_after.end()) {
      disconnect_pivot_from_slicers(wb, sheet_index, name);
    }
  }
}

// Shifts the AutoFilters of the tables on `sheet_index` through `edit`, dropping one the edit removed, and returns
// the serialized AutoFilters of the sheet and of those tables as they stand afterwards.
std::vector<std::string> shift_table_auto_filters(
    Workbook& wb, const Sheet& target, std::size_t sheet_index, const StructuralEdit& edit,
    const std::vector<std::pair<std::uint32_t, std::string>>& placeholders) {
  std::vector<std::string> filters_after;
  filters_after.push_back(io::auto_filter_xml(target.auto_filter()));
  for (TableMetadata& table : wb.mutable_tables()) {
    if (table.sheet_index != sheet_index) {
      continue;
    }
    if (AutoFilter* filter = table.auto_filter_xml.get();
        filter != nullptr && find_placeholder_ref(placeholders, table.id) == nullptr &&
        !shift_auto_filter(*filter, edit, /*header_delete_removes=*/false)) {
      table.auto_filter_xml.reset();
    }
    filters_after.push_back(io::auto_filter_xml(table.auto_filter_xml.get()));
  }
  return filters_after;
}

// The key the engine records a lookup of `entry` under.
eval::NameRefKey name_ref_key(const DefinedName& entry) {
  return eval::NameRefKey{entry.local_sheet_id >= 0 ? entry.local_sheet_id : eval::NameRefKey::kBookScope,
                          eval::name_record_key(entry.name)};
}

bool name_key_less(const eval::NameRefKey& a, const eval::NameRefKey& b) {
  return a.scope != b.scope ? a.scope < b.scope : a.name < b.name;
}

// The record key of every defined name, sorted and de-duplicated.
std::vector<eval::NameRefKey> name_record_keys(const DefinedNameTable& names) {
  std::vector<eval::NameRefKey> keys;
  keys.reserve(names.size());
  for (const DefinedName& entry : names.entries()) {
    keys.push_back(name_ref_key(entry));
  }
  sort_by_index(keys, name_key_less);
  keys.erase(std::unique(keys.begin(), keys.end()), keys.end());
  return keys;
}

// The keys in `before` that `names` no longer holds: the names the edit erased.
std::vector<eval::NameRefKey> erased_names(const std::vector<eval::NameRefKey>& before, const DefinedNameTable& names) {
  const std::vector<eval::NameRefKey> after = name_record_keys(names);
  std::vector<eval::NameRefKey> erased;
  for (const eval::NameRefKey& key : before) {
    if (!std::binary_search(after.begin(), after.end(), key, name_key_less)) {
      erased.push_back(key);
    }
  }
  return erased;
}

using NameText = std::pair<eval::NameRefKey, std::string>;

bool name_text_less(const NameText& a, const NameText& b) {
  return a.first == b.first ? a.second < b.second : name_key_less(a.first, b.first);
}

// Every defined name's record key with its body, sorted.
std::vector<NameText> name_texts(const DefinedNameTable& names) {
  std::vector<NameText> texts;
  texts.reserve(names.size());
  for (const DefinedName& entry : names.entries()) {
    texts.emplace_back(name_ref_key(entry), entry.formula);
  }
  sort_by_index(texts, name_text_less);
  return texts;
}

// The keys in `before` whose body `names` no longer holds: the names the edit rewrote or erased.
std::vector<eval::NameRefKey> rewritten_or_erased_names(const std::vector<NameText>& before,
                                                        const DefinedNameTable& names) {
  const std::vector<NameText> after = name_texts(names);
  std::vector<eval::NameRefKey> keys;
  for (const NameText& text : before) {
    if (!std::binary_search(after.begin(), after.end(), text, name_text_less)) {
      keys.push_back(text.first);
    }
  }
  keys.erase(std::unique(keys.begin(), keys.end()), keys.end());
  return keys;
}

// The record key of every defined name whose parsed body satisfies `pred`, in table order.
template <typename Pred>
std::vector<eval::NameRefKey> names_where(const DefinedNameTable& names, Pred pred) {
  std::vector<eval::NameRefKey> keys;
  const DefinedNameTable::BodyReadScope reading(names);
  for (const DefinedName& entry : names.entries()) {
    const parser::AstNode* root = names.parsed_body(entry, &eval::parse_name_body);
    if (root != nullptr && pred(*root)) {
      keys.push_back(name_ref_key(entry));
    }
  }
  return keys;
}

// The names whose readers' dependencies the edit changes other than by the cell rule, judged on the bodies before
// the rewrite: a body with a sheet-unqualified reference (it resolves against each reader's sheet) or one whose
// references do not all translate. A relative body names another cell from each reader, so no edit translates it.
std::vector<eval::NameRefKey> reshaped_names(const Workbook& wb, const DefinedNameTable& names, std::size_t sheet_index,
                                             const StructuralEdit& edit) {
  return names_where(names, [&](const parser::AstNode& root) {
    return eval::name_body_is_relative(root) || !eval::references_translate(root, std::nullopt, sheet_index, edit, wb);
  });
}

// The names and tables the readers of the edited sheet name, with every name reached through their bodies.
class ObjectGraph {
 public:
  ObjectGraph(const Workbook& wb, std::size_t sheet_index) : wb_(wb), sheet_index_(sheet_index) {}

  // The node of `object` as named from `scope_sheet`; a sheet-local name's body reads names in its own scope.
  std::uint32_t node_of(const eval::NamedObject& object, std::uint16_t scope_sheet) {
    const std::vector<DefinedName>& names = wb_.defined_name_table().entries();
    std::uint16_t scope = scope_sheet;
    std::uint64_t index = 0;
    if (object.table != nullptr) {
      scope = 0;
      index = names.size() + static_cast<std::size_t>(object.table - wb_.tables().data());
    } else {
      index = static_cast<std::size_t>(object.name - names.data());
      const std::int32_t local = object.name->local_sheet_id;
      if (local >= 0 && static_cast<std::size_t>(local) < wb_.sheet_count()) {
        scope = static_cast<std::uint16_t>(local);
      }
    }
    const auto [it, added] = index_.try_emplace((index << 16U) | scope, static_cast<std::uint32_t>(nodes_.size()));
    if (added) {
      nodes_.push_back(Node{object, scope, false});
    }
    return it->second;
  }

  // Decides for every node whether it reaches the edited sheet: a table on it, or a name whose body names a cell of
  // it or an object that reaches it. Call once, after the last `node_of`.
  void resolve() {
    const DefinedNameTable& names = wb_.defined_name_table();
    std::vector<std::uint64_t> named_by;  // (named node, naming node)
    std::vector<std::uint32_t> reached;
    std::vector<eval::NamedObject> objects;
    for (std::uint32_t n = 0; n < nodes_.size(); ++n) {  // grows as bodies name further objects
      const Node node = nodes_[n];
      if (node.object.table != nullptr) {
        nodes_[n].reaches = node.object.table->sheet_index == sheet_index_;
      } else if (const parser::AstNode* body = names.parsed_body(*node.object.name, &eval::parse_name_body)) {
        nodes_[n].reaches = eval::references_sheet(*body, std::nullopt, sheet_index_, wb_);
        objects.clear();
        eval::append_named_objects(*body, node.scope, wb_, objects);
        for (const eval::NamedObject& object : objects) {
          named_by.push_back((static_cast<std::uint64_t>(node_of(object, node.scope)) << 32U) | n);
        }
      }
      if (nodes_[n].reaches) {
        reached.push_back(n);
      }
    }
    sort_ascending(named_by);
    while (!reached.empty()) {
      const std::uint64_t named = reached.back();
      reached.pop_back();
      for (auto it = std::lower_bound(named_by.begin(), named_by.end(), named << 32U);
           it != named_by.end() && (*it >> 32U) == named; ++it) {
        const auto naming = static_cast<std::uint32_t>(*it);
        if (!nodes_[naming].reaches) {
          nodes_[naming].reaches = true;
          reached.push_back(naming);
        }
      }
    }
  }

  bool reaches(std::uint32_t node) const { return nodes_[node].reaches; }

 private:
  struct Node {
    eval::NamedObject object;
    std::uint16_t scope;
    bool reaches;
  };

  const Workbook& wb_;
  std::size_t sheet_index_;
  std::unordered_map<std::uint64_t, std::uint32_t> index_;
  std::vector<Node> nodes_;
};

// The members of `readers` (sorted, unique) off the edited sheet that can bracket a formula not among them, whatever
// they read through. A block of readers with nothing between them, the common fill, has none and needs no parse.
std::vector<eval::CellNodeId> bracket_ends(const std::vector<Sheet>& sheets, std::size_t sheet_index,
                                           const std::vector<eval::CellNodeId>& readers) {
  std::vector<eval::CellNodeId> ends;
  std::vector<std::uint64_t> on_sheet;
  std::vector<bool> is_end;
  for (std::size_t first = 0, last = 0; first < readers.size(); first = last) {
    const std::uint16_t sheet = readers[first].sheet_id;
    on_sheet.clear();
    for (; last < readers.size() && readers[last].sheet_id == sheet; ++last) {
      on_sheet.push_back(cell_key(readers[last].row, readers[last].col));
    }
    if (sheet == sheet_index) {
      continue;
    }
    is_end.assign(on_sheet.size(), false);
    const auto mark = [&](std::uint32_t row, std::uint32_t col) {
      const auto it = std::lower_bound(on_sheet.begin(), on_sheet.end(), cell_key(row, col));
      if (it != on_sheet.end() && *it == cell_key(row, col)) {
        is_end[static_cast<std::size_t>(it - on_sheet.begin())] = true;
      }
    };
    for_each_bracketed(on_sheet, [&](std::uint32_t row, std::uint32_t col, std::size_t, std::size_t) {
      if (!holds_formula(sheets[sheet], row, col)) {
        return;
      }
      // A reader behind the nearest one can be the nearest through its own object.
      for (std::uint32_t d = 1; d < kBracketSpan; ++d) {
        mark(row - d, col);
        mark(row + d, col);
        mark(row, col - d);
        mark(row, col + d);
      }
    });
    for (std::size_t i = 0; i < is_end.size(); ++i) {
      if (is_end[i]) {
        ends.push_back(readers[first + i]);
      }
    }
  }
  return ends;
}

// A defined name whose body names a cell of the edited sheet, or a table on it, with the formulas the engine recorded
// looking it up. `direct`: each of them names the object in its own text, as no name's body does.
struct SheetObject {
  eval::NamedObject object;
  bool direct;
  std::vector<eval::CellNodeId> readers;
};

// Every such object, judged on the bodies before the rewrite. An unqualified body reference resolves against each
// reader's sheet and names no cell. A name is not `direct` where another scope repeats its spelling, since
// `[0]!Name` is recorded for all of them.
std::vector<SheetObject> objects_on_sheet(const Workbook& wb, std::size_t sheet_index,
                                          const eval::RecalcEngine::LockedMutator& mutator) {
  const eval::ScopedEvalProfile profile_scope(wb.excel_profile(), wb.text_index_unit());
  const DefinedNameTable& names = wb.defined_name_table();
  const DefinedNameTable::BodyReadScope reading(names);
  std::vector<SheetObject> objects;
  std::vector<eval::NamedObject> in_bodies;
  for (const DefinedName& entry : names.entries()) {
    const parser::AstNode* body = names.parsed_body(entry, &eval::parse_name_body);
    if (body == nullptr) {
      continue;
    }
    eval::append_named_objects(*body, 0, wb, in_bodies);
    if (eval::references_sheet(*body, std::nullopt, sheet_index, wb)) {
      objects.push_back(SheetObject{eval::NamedObject{&entry, nullptr}, entry.local_sheet_id < 0,
                                    mutator.dependents_of_names({name_ref_key(entry)})});
    }
  }
  std::unordered_map<std::string, std::uint32_t> spellings;
  if (!objects.empty()) {
    for (const DefinedName& entry : names.entries()) {
      ++spellings[eval::name_record_key(entry.name)];
    }
  }
  for (const TableMetadata& table : wb.tables()) {
    if (table.sheet_index == sheet_index) {
      objects.push_back(SheetObject{eval::NamedObject{nullptr, &table}, true,
                                    mutator.dependents_of_tables({eval::name_record_key(table.name)})});
    }
  }
  std::unordered_set<const void*> named;
  for (const eval::NamedObject& object : in_bodies) {
    named.insert(object.name != nullptr ? static_cast<const void*>(object.name) : object.table);
  }
  for (SheetObject& entry : objects) {
    const DefinedName* name = entry.object.name;
    const void* key = name != nullptr ? static_cast<const void*>(name) : entry.object.table;
    if (named.count(key) != 0U || (name != nullptr && spellings[eval::name_record_key(name->name)] > 1U)) {
      entry.direct = false;
    }
  }
  return objects;
}

// Appends to `out` the formulas on `sheet` lying between two of `run`, readers through one object.
void append_bracketed(const std::vector<Sheet>& sheets, std::uint16_t sheet, const std::vector<std::uint64_t>& run,
                      std::vector<eval::CellNodeId>& out) {
  for_each_bracketed(run, [&](std::uint32_t row, std::uint32_t col, std::size_t, std::size_t) {
    if (holds_formula(sheets[sheet], row, col)) {
      out.push_back(make_node(sheet, row, col));
    }
  });
}

// `append_bracketed` for the objects the texts of `ends` name, over those that reach the edited sheet.
void append_bracketed_by_text(const std::vector<Sheet>& sheets, const Workbook& wb, std::size_t sheet_index,
                              const std::vector<eval::CellNodeId>& ends, std::vector<eval::CellNodeId>& out) {
  struct Read {
    std::uint32_t object;
    std::uint16_t sheet;
    std::uint64_t cell;
  };
  const eval::ScopedEvalProfile profile_scope(wb.excel_profile(), wb.text_index_unit());
  const DefinedNameTable::BodyReadScope reading(wb.defined_name_table());
  ObjectGraph graph(wb, sheet_index);
  std::vector<Read> reads;
  std::vector<eval::NamedObject> objects;
  Arena arena;
  for (const eval::CellNodeId reader : ends) {
    const Cell* cell = sheets[reader.sheet_id].cell_at(reader.row, reader.col);
    if (cell == nullptr || cell->formula_text.empty()) {
      continue;
    }
    arena.reset();
    const parser::AstNode* root = cell_formula_root(*cell, arena);
    if (root == nullptr) {
      continue;
    }
    objects.clear();
    eval::append_named_objects(*root, reader.sheet_id, wb, objects);
    for (const eval::NamedObject& object : objects) {
      reads.push_back(Read{graph.node_of(object, reader.sheet_id), reader.sheet_id, cell_key(reader.row, reader.col)});
    }
  }
  if (reads.size() < 2) {
    return;
  }
  graph.resolve();
  sort_by_index(reads, [](const Read& a, const Read& b) {
    return std::tie(a.object, a.sheet, a.cell) < std::tie(b.object, b.sheet, b.cell);
  });
  std::vector<std::uint64_t> run;
  for (std::size_t first = 0, last = 0; first < reads.size(); first = last) {
    const Read& head = reads[first];
    run.clear();
    for (; last < reads.size() && reads[last].object == head.object && reads[last].sheet == head.sheet; ++last) {
      run.push_back(reads[last].cell);
    }
    if (run.size() > 1 && graph.reaches(head.object)) {
      append_bracketed(sheets, head.sheet, run, out);
    }
  }
}

// The formulas lying between two readers that go through one object: a defined name, a named LAMBDA included, or a
// table, whichever of its columns they read. The object is the one a reader's own text names, so a name over a table
// and the table are two; only one that reaches the edited sheet counts. `readers` is the sorted union of the readers of
// `objects`. A `direct` object's come from the engine's record, and a text is parsed only where that cannot tell.
std::vector<eval::CellNodeId> bracketed_by_object_readers(const std::vector<Sheet>& sheets, const Workbook& wb,
                                                          std::size_t sheet_index,
                                                          const std::vector<SheetObject>& objects,
                                                          const std::vector<eval::CellNodeId>& readers) {
  std::vector<eval::CellNodeId> bracketed;
  std::vector<eval::CellNodeId> by_text;
  std::vector<std::uint64_t> run;
  for (const SheetObject& entry : objects) {
    if (!entry.direct) {
      by_text.insert(by_text.end(), entry.readers.begin(), entry.readers.end());
      continue;
    }
    for (std::size_t first = 0, last = 0; first < entry.readers.size(); first = last) {
      const std::uint16_t sheet = entry.readers[first].sheet_id;
      run.clear();
      for (; last < entry.readers.size() && entry.readers[last].sheet_id == sheet; ++last) {
        run.push_back(cell_key(entry.readers[last].row, entry.readers[last].col));
      }
      if (sheet != sheet_index) {
        append_bracketed(sheets, sheet, run, bracketed);
      }
    }
  }
  if (objects.empty() || (objects.size() == 1U && objects.front().direct)) {
    return bracketed;
  }
  // The engine records nothing for the body of a LAMBDA no call invokes, so beside one every text is read.
  std::vector<eval::CellNodeId> ends = bracket_ends(sheets, sheet_index, readers);
  const bool holds_lambda = std::any_of(ends.begin(), ends.end(), [&](eval::CellNodeId reader) {
    const Cell* cell = sheets[reader.sheet_id].cell_at(reader.row, reader.col);
    return cell != nullptr && strings::case_insensitive_contains(cell->formula_text, "LAMBDA");
  });
  if (!holds_lambda) {
    eval::sort_unique_cell_ids(by_text);
    ends.erase(std::remove_if(ends.begin(), ends.end(),
                              [&](eval::CellNodeId reader) { return !eval::sorted_cells_contain(by_text, reader); }),
               ends.end());
  }
  append_bracketed_by_text(sheets, wb, sheet_index, ends, bracketed);
  return bracketed;
}

// A name the edit rewrote or erased changes what its readers compute even where a reader keeps its text and key,
// so each reader clears its spill and recomputes, as a name retarget does. Learned edges go with them.
void dirty_name_readers(std::vector<Sheet>& sheets, const eval::RecalcEngine::LockedMutator& mutator,
                        const std::vector<eval::CellNodeId>& readers) {
  mutator.drop_learned_dependencies();
  for (const eval::CellNodeId reader : readers) {
    sheets[reader.sheet_id].clear_spill(reader.row, reader.col);
    mutator.mark_dirty(reader);
  }
}

// Compact range owners over the moved region read cells that moved or vanished without any cell write.
void mark_moved_range_dependents_dirty(const eval::RecalcEngine::LockedMutator& mutator, std::size_t sheet_index,
                                       const StructuralEdit& edit) {
  eval::CellRangeDependency moved;
  moved.sheet_id = static_cast<std::uint16_t>(sheet_index);
  const std::uint32_t across_first = edit.band.has_value() ? edit.band->first : 0U;
  moved.row_first = edit.row_axis ? edit.index : across_first;
  moved.row_last = edit.row_axis || !edit.band.has_value() ? Sheet::kMaxRows - 1U : edit.band->last;
  moved.col_first = edit.row_axis ? across_first : edit.index;
  moved.col_last = !edit.row_axis || !edit.band.has_value() ? Sheet::kMaxCols - 1U : edit.band->last;
  mutator.mark_range_dependents_dirty(moved);
}

// Map each snapshotted anchor through the edit; deleted anchors and non-formula cells are skipped.
void redirty_committed_spill_anchors(const eval::RecalcEngine::LockedMutator& mutator, const Sheet& target,
                                     std::size_t sheet_index, const StructuralEdit& edit,
                                     const std::vector<SpillFootprint>& committed_before) {
  for (const SpillFootprint& footprint : committed_before) {
    std::uint32_t row = footprint.anchor_row;
    std::uint32_t col = footprint.anchor_col;
    if (!shift_cell(edit, row, col)) {
      continue;
    }
    const Cell* cell = target.cell_at(row, col);
    if (cell == nullptr || cell->formula_text.empty()) {
      continue;
    }
    mutator.mark_dirty(make_node(sheet_index, row, col));
  }
}

// Restores the pending-footprint records and error details snapshotted before the edit, mapped through it, and
// dirties the pending anchors that survive.
void restore_pending_spill_state(const eval::RecalcEngine::LockedMutator& mutator, Sheet& target,
                                 std::size_t sheet_index, const StructuralEdit& edit,
                                 const std::vector<BlockedSpillFootprint>& blocked_before,
                                 const std::vector<std::pair<CellAddress, CellErrorDetail>>& details_before) {
  std::vector<BlockedSpillFootprint> blocked_mapped = remap_blocked_spill_footprints(blocked_before, edit);
  // Do not resurrect a record whose formula anchor was deleted or moved past
  // the grid. The cell store has already completed the physical move, so a
  // formula check is stable while the engine mutex is held.
  blocked_mapped.erase(std::remove_if(blocked_mapped.begin(), blocked_mapped.end(),
                                      [&](const auto& footprint) {
                                        const Cell* cell = target.cell_at(footprint.anchor_row, footprint.anchor_col);
                                        return cell == nullptr || cell->formula_text.empty();
                                      }),
                       blocked_mapped.end());
  target.restore_blocked_spill_footprints(std::move(blocked_mapped));
  if (!details_before.empty()) {
    target.replace_error_details(remap_error_details(details_before, edit));
  }
  // Sheet-local row/column edits remap the pending spill-footprint reverse
  // index alongside formula cells.  Dirty the surviving anchors at their new
  // coordinates; the next recalc retries each formula against the moved
  // blocker/footprint. Anchors deleted or shifted past the grid were dropped
  // by the Sheet remap and therefore do not appear here.
  for (const CellAddress anchor : target.blocked_spill_anchors()) {
    mutator.mark_dirty(make_node(sheet_index, anchor.row, anchor.col));
  }
}

// The state of the edited sheet and its tables read before the edit rewrites anything, which the fixups after the
// physical move compare against or restore.
struct PreEditSnapshot {
  std::vector<std::string> table_refs_before;
  // Table ids in the order of `table_refs_before`; the edit may remove tables, so later lookups go by id.
  std::vector<std::uint32_t> table_ids_before;
  // The calculated columns' formulas, in the same order, of a table with a header row whose first data row the
  // inserted rows take; empty for every other table.
  std::vector<std::vector<std::string>> table_formulas_before;
  std::vector<std::pair<std::uint32_t, std::string>> placeholders;
  bool had_sheet_filter = false;
  std::vector<std::string> filters_before;
  std::vector<BlockedSpillFootprint> blocked_before;
  std::vector<std::pair<CellAddress, CellErrorDetail>> details_before;
  std::vector<SpillFootprint> committed_before;
  std::vector<eval::CellNodeId> three_d_owners;
  std::vector<eval::NameRefKey> name_keys_before;
  std::vector<NameText> name_texts_before;
  // `name_record_key` of every table the edit reshapes, as predicted before the re-key.
  std::vector<std::string> reshaped_tables;
  // New keys of the formulas the re-key handed back for registration.
  std::vector<eval::CellNodeId> again;
};

// The fixups after the cells of `target` have moved: the tables, slicers, AutoFilters, defined names, dependency
// graph and spill state that follow the edit.
[[gnu::noinline]] void finish_row_col_edit(Workbook& wb, std::vector<Sheet>& sheets,
                                           const eval::RecalcEngine::LockedMutator& mutator,
                                           DefinedNameTable& defined_names, std::size_t sheet_index,
                                           const StructuralEdit& edit, bool names_changed,
                                           const TableLossTransform& local_rewrite, PreEditSnapshot& snapshot) {
  Sheet& target = sheets[sheet_index];
  const std::vector<std::string>& table_refs_before = snapshot.table_refs_before;
  const std::vector<std::pair<std::uint32_t, std::string>>& placeholders = snapshot.placeholders;
  const bool had_sheet_filter = snapshot.had_sheet_filter;
  const std::vector<std::string>& filters_before = snapshot.filters_before;
  const std::vector<BlockedSpillFootprint>& blocked_before = snapshot.blocked_before;
  const std::vector<std::pair<CellAddress, CellErrorDetail>>& details_before = snapshot.details_before;
  const std::vector<SpillFootprint>& committed_before = snapshot.committed_before;
  const std::vector<eval::CellNodeId>& three_d_owners = snapshot.three_d_owners;
  // A table the edit deleted whole takes its slicers and their caches with it, and so does a deleted column.
  for (std::size_t i = 0; i < wb.tables().size(); ++i) {
    const TableMetadata& table = wb.tables()[i];
    if (table.sheet_index != sheet_index || table.ref == table_refs_before[i]) {
      continue;
    }
    std::vector<std::string> dropped;
    if (!parse_a1_rectangle(table.ref).has_value()) {
      dropped = remove_table_slicers_locked(wb, table.id);
    } else if (const std::optional<MergeRange> before = parse_a1_rectangle(table_refs_before[i]);
               before.has_value() && edit.is_delete && !edit.row_axis) {
      std::vector<std::uint32_t> ids;
      const auto [first, last] = deleted_table_columns(table, *before, edit);
      for (std::size_t column = first; column < last; ++column) {
        ids.push_back(table.columns[column].id);
      }
      dropped = remove_column_slicers_locked(wb, table.id, ids);
    }
    names_changed = erase_slicer_cache_names(defined_names, dropped) || names_changed;
  }
  const std::vector<std::string> changed_tables = update_tables_for_row_col_edit(
      wb, wb.mutable_tables(), target, sheet_index, table_refs_before, snapshot.table_formulas_before, mutator, edit,
      new_workbook_defaults(wb.excel_profile().locale).column_word);
  for (TableMetadata& table : wb.mutable_tables()) {
    if (const std::string* ref = find_placeholder_ref(placeholders, table.id); ref != nullptr) {
      table.ref = *ref;
    }
  }
  update_shared_formula_groups(target, local_rewrite);
  sync_table_spill_barriers_locked(sheets, mutator, wb.tables());
  std::vector<std::string> filters_after = shift_table_auto_filters(wb, target, sheet_index, edit, placeholders);
  // A sheet AutoFilter the edit removed takes its `_FilterDatabase` name with it.
  if (had_sheet_filter && !target.has_auto_filter() && erase_filter_database_name(defined_names, sheet_index)) {
    names_changed = true;
  }
  if (filters_after != filters_before) {
    mark_row_visibility_dependents_dirty_locked(sheets, mutator, defined_names);
  }
#ifndef NDEBUG
  // Every table whose ref changed was either predicted reshaped or moved by the cell rule. Removal keeps the
  // survivors in order, so each one is the next snapshot entry with its id.
  std::size_t next_before = 0;
  for (const TableMetadata& table : wb.tables()) {
    while (next_before < snapshot.table_ids_before.size() && snapshot.table_ids_before[next_before] != table.id) {
      ++next_before;
    }
    assert(next_before < snapshot.table_ids_before.size() && "a row or column edit adds no table");
    const std::string& ref_before = table_refs_before[next_before++];
    if (table.ref == ref_before || std::find(snapshot.reshaped_tables.begin(), snapshot.reshaped_tables.end(),
                                             eval::name_record_key(table.name)) != snapshot.reshaped_tables.end()) {
      continue;
    }
    const std::optional<MergeRange> before = parse_a1_rectangle(ref_before);
    MergeRange moved;
    assert(before.has_value() && rect_fate(edit, *before, &moved) == RectFate::kTranslated &&
           parse_a1_rectangle(table.ref) == std::optional<MergeRange>(moved) &&
           "a table the edit reshapes was missed before the re-key");
  }
#endif
  // The formulas the re-key handed back, and the readers of names the edit erased, register against the moved
  // sheet and the updated tables.
  std::vector<eval::CellNodeId>& again = snapshot.again;
  if (const std::vector<eval::NameRefKey> erased = erased_names(snapshot.name_keys_before, defined_names);
      !erased.empty()) {
    const std::vector<eval::CellNodeId> readers = mutator.dependents_of_names(erased);
    again.insert(again.end(), readers.begin(), readers.end());
    eval::sort_unique_cell_ids(again);
  }
  register_formula_cells(again, sheets, mutator, wb);
  // What they read was reshaped, so they recompute.
  for (const eval::CellNodeId cell : again) {
    mutator.mark_dirty(cell);
  }
  reregister_three_d_span_owners_after_row_col_edit(three_d_owners, sheets, mutator, wb, sheet_index, edit);
  mutator.finish_structural_edit(wb);
  // A reader of a moved or resized table keeps its text and its key, yet reads the table's position.
  if (!changed_tables.empty()) {
    std::vector<std::string> keys;
    keys.reserve(changed_tables.size());
    for (const std::string& name : changed_tables) {
      keys.push_back(eval::name_record_key(name));
    }
    for (const eval::CellNodeId reader : mutator.dependents_of_tables(keys)) {
      mutator.mark_dirty(reader);
    }
  }
  if (names_changed) {
    dirty_name_readers(
        sheets, mutator,
        mutator.dependents_of_names(rewritten_or_erased_names(snapshot.name_texts_before, defined_names)));
  }
  mark_moved_range_dependents_dirty(mutator, sheet_index, edit);
  redirty_committed_spill_anchors(mutator, target, sheet_index, edit, committed_before);
  restore_pending_spill_state(mutator, target, sheet_index, edit, blocked_before, details_before);
}

// Precondition: caller holds the engine mutex for the lifetime of the `LockedMutator&`. The compound edit (the
// engine re-key plus the eventual `Sheet::insert_rows` / `delete_rows` / `insert_cols` / `delete_cols`) runs in
// that one critical section, so a concurrent `recalc_parallel` sees the pre-edit state or the patched one, never a
// half-applied edit. Every step that can fail runs before the first engine mutation, so a refused edit leaves the
// engine as it was.
//
// The engine moves its cell-keyed state by the cell rule (`shift_cell`) in place; only the formulas whose
// dependencies do not follow that rule register again: reshaped references (`references_translate`), readers of
// reshaped names and tables, opaque formulas, and the formulas the re-key hands back.
//
// `edit` carries a band for Insert / Delete Cells: then only the band's cells
// move, references follow the band rule of `RowColShiftTransform`, and the row
// and column geometry (drawing anchors included) stays.
[[gnu::noinline]] Expected<void, Error> apply_row_col_edit_operation(Workbook& wb, std::vector<Sheet>& sheets,
                                                                     const eval::RecalcEngine::LockedMutator& mutator,
                                                                     DefinedNameTable& defined_names,
                                                                     std::size_t sheet_index,
                                                                     const StructuralEdit& edit) {
  RETURN_IF_ERROR(detail::apply_row_col_edit(wb, sheet_index, edit));
  const std::string target_sheet_name = sheets[sheet_index].name();
  const sheet_names::NameList sheet_list = detail::sheet_name_list(sheets);
  const parser::RowColShiftTransform name_transform =
      detail::shift_transform(target_sheet_name, edit, /*local_means_target=*/false, &sheet_list);
  const parser::RowColShiftTransform local_transform =
      detail::shift_transform(target_sheet_name, edit, /*local_means_target=*/true, &sheet_list);
  const sheet_names::NameList table_list = sheet_names::table_name_list(wb.tables());
  const std::vector<TableLoss> losses = table_losses(wb.tables(), sheet_index, edit);
  const TableLossTransform name_rewrite(name_transform, losses, &table_list);
  const TableLossTransform local_rewrite(local_transform, losses, &table_list);
  const parser::RowColShiftTransform name_body_transform = name_transform.for_name_body();
  const parser::RowColShiftTransform local_body_transform = local_transform.for_name_body();
  const TableLossTransform name_body_rewrite(name_body_transform, losses, &table_list);
  const TableLossTransform local_body_rewrite(local_body_transform, losses, &table_list);
  // Chart refs are always sheet-qualified, so the unowned policy is the right one.
  chart_ref::rewrite_all(wb, name_rewrite);

  // The caches whose source this edit marks as edited, judged against the source before the edit.
  std::vector<pivot::PivotCache*> edited_sources;
  for (const std::unique_ptr<pivot::PivotCache>& cache : wb.mutable_pivot_caches()) {
    if (cache != nullptr && EditMarksSourceEdited(wb, sheets, *cache, sheet_index, edit)) {
      edited_sources.push_back(cache.get());
    }
  }
  // `apply_row_col_edit` above rejected an out-of-range `sheet_index`, and `Workbook::kMaxSheets` bounds
  // `sheet_count()`, so the narrowing to the dep graph's 16-bit sheet id keeps the index intact.
  const auto sheet_id = static_cast<std::uint16_t>(sheet_index);
  PreEditSnapshot snapshot;
  snapshot.three_d_owners = mutator.three_d_span_owners_covering_sheet(sheet_id);
  snapshot.name_keys_before = name_record_keys(defined_names);
  snapshot.name_texts_before = name_texts(defined_names);
  // Names are judged against their bodies before the rewrite. A formula reaching a shifted range only through a
  // name keeps its text, so its readers are found through the names they looked up.
  const std::vector<eval::NameRefKey> changed_names = reshaped_names(wb, defined_names, sheet_index, edit);
  // Formulas reading the edited sheet through a name or a table recalculate with it, and those they bracket.
  const std::vector<SheetObject> sheet_objects = objects_on_sheet(wb, sheet_index, mutator);
  std::vector<eval::CellNodeId> object_readers;
  for (const SheetObject& entry : sheet_objects) {
    object_readers.insert(object_readers.end(), entry.readers.begin(), entry.readers.end());
  }
  if (sheet_objects.size() > 1U) {
    eval::sort_unique_cell_ids(object_readers);
  }
  const std::vector<eval::CellNodeId> bracketed =
      bracketed_by_object_readers(sheets, wb, sheet_index, sheet_objects, object_readers);
  std::vector<const parser::RefTransform*> per_sheet_transforms(sheets.size(), &name_rewrite);
  per_sheet_transforms[sheet_index] = &local_rewrite;
  std::vector<const parser::RefTransform*> per_sheet_body_transforms(sheets.size(), &name_body_rewrite);
  per_sheet_body_transforms[sheet_index] = &local_body_rewrite;
  bool names_changed = rewrite_defined_names(defined_names, per_sheet_body_transforms, name_body_rewrite);
  // Snapshot the pending-footprint records before the edit, and restore the mapped records after the physical move.
  Sheet& target = sheets[sheet_index];
  snapshot.blocked_before = target.blocked_spill_footprints();
  snapshot.details_before = target.error_details();
  // The edit clears committed spills; snapshot their anchors so those formulas are re-dirtied.
  snapshot.committed_before = target.committed_spill_footprints();
  Arena cycle_arena;
  TakenCycleState cycle_state = take_cycle_state(sheets, mutator, wb, cycle_arena);
  // AutoFilters on the edited sheet, serialized before the move, to detect a
  // change that alters which hidden rows count as filtered.
  snapshot.had_sheet_filter = target.has_auto_filter();
  std::vector<std::string>& filters_before = snapshot.filters_before;
  filters_before.push_back(io::auto_filter_xml(target.auto_filter()));
  for (const TableMetadata& table : wb.tables()) {
    if (table.sheet_index == sheet_index) {
      filters_before.push_back(io::auto_filter_xml(table.auto_filter_xml.get()));
    }
  }
  // Every table's `ref` before the rewrite, by index, to tell which ones the edit moved or resized.
  std::vector<std::string>& table_refs_before = snapshot.table_refs_before;
  table_refs_before.reserve(wb.tables().size());
  for (const TableMetadata& table : wb.tables()) {
    table_refs_before.push_back(table.ref);
    snapshot.table_ids_before.push_back(table.id);
    std::vector<std::string>& formulas_before = snapshot.table_formulas_before.emplace_back();
    if (const std::optional<MergeRange> rect = parse_a1_rectangle(table.ref);
        rect.has_value() && table.sheet_index == sheet_index && table.header_row && edit.row_axis && !edit.is_delete &&
        edit.index == rect->first_row + 1U) {
      for (const TableColumn& column : table.columns) {
        formulas_before.push_back(column.calculated_column_formula);
      }
    }
    if (eval::table_reshaped(table, sheet_index, edit)) {
      snapshot.reshaped_tables.push_back(eval::name_record_key(table.name));
    }
  }
  snapshot.placeholders = collect_placeholder_tables(wb, sheet_index, edit);

  RowColFormulas formulas =
      collect_row_col_formulas(sheets, wb, target_sheet_name, sheet_index, edit, losses, &table_list);
  std::vector<eval::CellNodeId>& reregister = formulas.reregister;
  formulas.scope.insert(formulas.scope.end(), object_readers.begin(), object_readers.end());
  formulas.scope.insert(formulas.scope.end(), bracketed.begin(), bracketed.end());
  if (!changed_names.empty()) {
    const std::vector<eval::CellNodeId> readers = mutator.dependents_of_names(changed_names);
    reregister.insert(reregister.end(), readers.begin(), readers.end());
  }
  if (!snapshot.reshaped_tables.empty()) {
    const std::vector<eval::CellNodeId> readers = mutator.dependents_of_tables(snapshot.reshaped_tables);
    reregister.insert(reregister.end(), readers.begin(), readers.end());
  }
  // A removed formula leaves first, waking its readers; a moved one hands its host subscriptions over below.
  for (const FormulaUpdate& update : formulas.updates) {
    if (update.dropped) {
      mutator.unregister_formula(update.old_node);
    } else if (update.old_node != update.new_node) {
      wb.host_tokens().release_cell(update.old_node);
    }
  }
  reregister.erase(std::remove_if(reregister.begin(), reregister.end(),
                                  [&](eval::CellNodeId cell) {
                                    return cell.sheet_id == sheet_id && !shift_cell(edit, cell.row, cell.col);
                                  }),
                   reregister.end());
  eval::sort_unique_cell_ids(reregister);
  snapshot.again = mutator.rekey_for_structural_edit(sheet_id, edit, reregister, formulas.rewritten);
  // Carried subscriptions land only after every old key is released, so a reused key never loses them.
  for (const FormulaUpdate& update : formulas.updates) {
    if (!update.host_touches.empty()) {
      wb.host_tokens().commit_cell(update.new_node, update.host_touches);
    }
  }
  // The edit's recalculation scope recomputes; the formulas reading it follow through the dirty set.
  for (eval::CellNodeId cell : formulas.scope) {
    if (cell.sheet_id != sheet_id || shift_cell(edit, cell.row, cell.col)) {
      mutator.mark_dirty(cell);
    }
  }
  apply_row_col_texts(formulas.updates, wb);
  rebase_calculated_columns_for_row_delete(wb.mutable_tables(), sheet_index, edit, wb.held_prefix_filter());
  // Metadata formulas follow the same per-sheet policy as cell formulas: a
  // qualified reference to the edited sheet shifts no matter which sheet owns
  // the rule, while an unqualified one is in scope only on the edited sheet.
  // The text is rewritten against pre-edit coordinates, like the cells above
  // and unlike the sqref/anchor rectangles, which `Sheet::insert_rows` and
  // friends move afterwards.
  CfPieceEdit cf_pieces = take_cf_piece_edit(wb, sheet_index, edit);
  DvPieceEdit dv_pieces = take_dv_piece_edit(sheets[sheet_index], edit);
  rewrite_sheet_metadata_formulas(wb, sheets, per_sheet_transforms, wb.mutable_tables(), wb.mutable_pivot_caches(), {},
                                  {}, {}, name_rewrite);
  for (pivot::PivotCache* cache : edited_sources) {
    cache->set_source_clean(false);
  }
  apply_physical_move(wb, target, defined_names, sheet_index, edit, names_changed);
  put_piece_edit(target.mutable_conditional_formats(), std::move(cf_pieces));
  put_piece_edit(target.mutable_validations(), std::move(dv_pieces));
  finish_row_col_edit(wb, sheets, mutator, defined_names, sheet_index, edit, names_changed, local_rewrite, snapshot);
  const auto shift_cycle_anchors = [&](auto& entries) {
    move_and_compact(entries, [&](auto& entry) {
      return entry.cell.sheet_id != sheet_index || shift_cell(edit, entry.cell.row, entry.cell.col);
    });
  };
  shift_cycle_anchors(cycle_state.cells);
  shift_cycle_anchors(cycle_state.blocks);
  restore_cycle_state(sheets, mutator, std::move(cycle_state));
  return Expected<void, Error>::Ok();
}

}  // namespace

Expected<void, Error> Workbook::insert_rows(std::size_t sheet_index, std::uint32_t row, std::uint32_t count) {
  // The whole edit — including the engine re-key and the eventual
  // `Sheet::insert_rows` — must run under a single hold of the engine
  // mutex. A concurrent `recalc_parallel` holds the same mutex for its
  // full pass, so the compound mutation either runs entirely before
  // or entirely after a recalc, never half-applied alongside it. The
  // `LockedMutator` facade routes through the engine's `*_locked` API
  // and assumes this lock is already held.
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  const eval::RecalcEngine::LockedMutator mutator = engine_->locked_mutator();
  return apply_row_col_edit_operation(*this, sheets_, mutator, defined_names_, sheet_index,
                                      StructuralEdit{row, count, false, true});
}

Expected<void, Error> Workbook::delete_rows(std::size_t sheet_index, std::uint32_t row, std::uint32_t count) {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  return apply_row_delete_locked(sheet_index, StructuralEdit{row, count, true, true});
}

Expected<void, Error> Workbook::apply_row_delete_locked(std::size_t sheet_index, const StructuralEdit& edit) {
  const eval::RecalcEngine::LockedMutator mutator = engine_->locked_mutator();
  RETURN_IF_ERROR(detail::check_edit_arguments(*this, sheet_index, edit));
  ASSIGN_OR_RETURN(const std::vector<std::uint32_t> emptied, detail::tables_emptied_by(*this, sheet_index, edit));
  if (emptied.empty()) {
    return apply_row_col_edit_operation(*this, sheets_, mutator, defined_names_, sheet_index, edit);
  }
  RETURN_IF_ERROR(detail::check_structure_edit(*this, sheet_index, edit));
  // The first data row stays: only the rows below it go.
  if (edit.count > 1U) {
    StructuralEdit rest = edit;
    ++rest.index;
    --rest.count;
    RETURN_IF_ERROR(apply_row_col_edit_operation(*this, sheets_, mutator, defined_names_, sheet_index, rest));
  }
  for (TableMetadata& table : tables_) {
    const std::optional<MergeRange> rect = detail::table_rect_on_sheet(table, sheet_index);
    if (!rect.has_value() || std::find(emptied.begin(), emptied.end(), table.id) == emptied.end()) {
      continue;
    }
    for (std::uint32_t col = rect->first_col; col <= rect->last_col; ++col) {
      if (sheets_[sheet_index].cell_at(edit.index, col) != nullptr) {
        put_cell_value_locked(sheet_index, edit.index, col, Value::blank());
      }
    }
    table.insert_row = true;
  }
  return Expected<void, Error>::Ok();
}

Expected<void, Error> Workbook::insert_cols(std::size_t sheet_index, std::uint32_t col, std::uint32_t count) {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  const eval::RecalcEngine::LockedMutator mutator = engine_->locked_mutator();
  return apply_row_col_edit_operation(*this, sheets_, mutator, defined_names_, sheet_index,
                                      StructuralEdit{col, count, false, false});
}

Expected<void, Error> Workbook::delete_cols(std::size_t sheet_index, std::uint32_t col, std::uint32_t count) {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  const eval::RecalcEngine::LockedMutator mutator = engine_->locked_mutator();
  return apply_row_col_edit_operation(*this, sheets_, mutator, defined_names_, sheet_index,
                                      StructuralEdit{col, count, true, false});
}

// @size-budget: 13 KB
// Insert/Delete Cells: the band entry below and the band paths of the shared row/column edit.
Expected<void, Error> Workbook::insert_cells(std::size_t sheet_index, const MergeRange& range, CellShift shift) {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  return apply_band_edit_locked(sheet_index, range, shift, /*is_delete=*/false);
}

Expected<void, Error> Workbook::delete_cells(std::size_t sheet_index, const MergeRange& range, CellShift shift) {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  return apply_band_edit_locked(sheet_index, range, shift, /*is_delete=*/true);
}

Expected<void, Error> Workbook::apply_band_edit_locked(std::size_t sheet_index, const MergeRange& range,
                                                       CellShift shift, bool is_delete) {
  RETURN_IF_ERROR(check_sheet_index(sheet_index, sheets_.size()));
  const bool known =
      shift == CellShift::kDown || shift == CellShift::kRight || shift == CellShift::kUp || shift == CellShift::kLeft;
  if (!known || (shift == CellShift::kDown || shift == CellShift::kRight) == is_delete) {
    return make_error(FormulonErrorCode::kInvalidArgument,
                      is_delete ? "shift must be up or left" : "shift must be down or right");
  }
  ASSIGN_OR_RETURN(const StructuralEdit edit, detail::band_edit_of(range, shift));
  if (edit.is_delete && edit.row_axis) {
    return apply_row_delete_locked(sheet_index, edit);
  }
  const eval::RecalcEngine::LockedMutator mutator = engine_->locked_mutator();
  return apply_row_col_edit_operation(*this, sheets_, mutator, defined_names_, sheet_index, edit);
}

}  // namespace formulon
