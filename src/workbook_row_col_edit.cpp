//
// Row and column insert/delete for `Workbook`: the formula rewrite and
// dependency-graph re-keying around `Sheet`'s cell-store shift, plus the
// spill, AutoFilter and defined-name bookkeeping that follows it.

#include <algorithm>
#include <cassert>
#include <cstddef>
#include <cstdint>
#include <iterator>
#include <map>
#include <memory>
#include <mutex>
#include <optional>
#include <set>
#include <string>
#include <string_view>
#include <tuple>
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
#include "eval/dep_extractor.h"
#include "eval/dep_graph.h"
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
#include "parser/ast_format_r1c1.h"
#include "parser/ast_shift.h"
#include "parser/parser.h"
#include "parser/ref_transforms.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_source.h"
#include "pivot/pivot_table.h"
#include "sheet.h"
#include "sheet_metadata.h"
#include "sheet_name.h"
#include "sheet_passthrough.h"
#include "styles.h"
#include "table.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/formula_text.h"
#include "utils/index_sort.h"
#include "utils/status_macros.h"
#include "workbook.h"
#include "workbook_formula_index.h"
#include "workbook_internal.h"
#include "workbook_ref_rewrite.h"
#include "workbook_sheet_mutation.h"
#include "workbook_table_loss.h"

namespace formulon {

namespace {

// The reference transform of `edit` on `target_sheet`, confined to its band
// when it has one.
parser::RowColShiftTransform shift_transform(std::string_view target_sheet, const StructuralEdit& edit,
                                             bool local_means_target, const sheet_names::NameList* sheet_list) {
  const parser::RowColAxis axis = edit.row_axis ? parser::RowColAxis::kRow : parser::RowColAxis::kCol;
  const parser::RowColEdit kind = edit.is_delete ? parser::RowColEdit::kDelete : parser::RowColEdit::kInsert;
  if (edit.band.has_value()) {
    return parser::RowColShiftTransform(target_sheet, axis, kind, edit.index, edit.count, *edit.band,
                                        local_means_target, sheet_list);
  }
  return parser::RowColShiftTransform(target_sheet, axis, kind, edit.index, edit.count, local_means_target, sheet_list);
}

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
// does), and which had their text rewritten.
struct RowColFormulas {
  std::vector<FormulaUpdate> updates;
  std::vector<eval::CellNodeId> reregister;
  std::vector<eval::CellNodeId> rewritten;
};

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
  for (std::size_t sheet_idx = 0; sheet_idx < sheets.size(); ++sheet_idx) {
    Sheet& sheet = sheets[sheet_idx];
    const bool local_means_target = sheet_names::equal(sheet.name(), target_sheet);
    const parser::RowColShiftTransform shift = shift_transform(target_sheet, edit, local_means_target, &sheet_list);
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
        std::string rewritten;
        parser_arena.reset();
        if (!body.empty()) {
          if (const parser::AstNode* root = cell_formula_root(cell, parser_arena); root != nullptr) {
            translates = dropped || eval::references_translate(*root, old_node.sheet_id, target_index, edit, workbook);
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

// Gives a table the column entries its rewritten `ref` spans: a column delete
// removes the deleted columns' entries, and an insert inside the table adds
// entries named from their left neighbour (`detail::add_table_columns_locked`).
// `before` is the table's extent before the edit.
void update_table_columns(TableMetadata& table, const MergeRange& before, const MergeRange& after, Sheet& sheet,
                          std::size_t sheet_index, const eval::RecalcEngine::LockedMutator& mutator,
                          const StructuralEdit& edit, std::string_view column_word) {
  const std::uint64_t edit_end = edit.end();
  if (edit.is_delete) {
    // The deleted columns inside the table, as offsets from its first column.
    const std::uint64_t lo = std::max<std::uint64_t>(edit.index, before.first_col);
    const std::uint64_t hi = std::min<std::uint64_t>(edit_end, before.last_col + 1ULL);
    const std::size_t size = table.columns.size();
    if (lo < hi && lo - before.first_col < size) {
      table.columns.erase(
          table.columns.begin() + static_cast<std::ptrdiff_t>(lo - before.first_col),
          table.columns.begin() + static_cast<std::ptrdiff_t>(std::min<std::uint64_t>(hi - before.first_col, size)));
    }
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
                                              const StructuralEdit& edit) {
  if (!edit.row_axis || !edit.is_delete) {
    return;
  }
  for (TableMetadata& table : tables) {
    const std::optional<MergeRange> rect =
        table.sheet_index == sheet_index ? parse_a1_rectangle(table.ref) : std::nullopt;
    if (!rect.has_value() || (edit.band.has_value() && band_fit(*rect, edit) != BandFit::kInside)) {
      continue;
    }
    const std::uint64_t anchor = static_cast<std::uint64_t>(rect->first_row) + (table.header_row ? 1U : 0U);
    const std::uint64_t last_data = static_cast<std::uint64_t>(rect->last_row) - (table.totals_row ? 1U : 0U);
    if (edit.index <= anchor && anchor < edit.end() && edit.end() <= last_data) {
      detail::shift_calculated_column_anchor(table, static_cast<std::int32_t>(edit.end() - anchor));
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
std::vector<std::string> update_tables_for_row_col_edit(const Workbook& wb, std::vector<TableMetadata>& tables,
                                                        Sheet& sheet, std::size_t sheet_index,
                                                        const std::vector<std::string>& refs_before,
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
      // Rows inserted at the first data row moved the formulas' anchor cell down; the anchor stays put.
      if (table.header_row && edit.index == after->first_row + 1U) {
        detail::shift_calculated_column_anchor(table, -static_cast<std::int32_t>(edit.count));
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
  // only retains (an `.xlsb` sheet without notes) is rewritten in place.
  std::optional<Geometry> geo;
  const io::LineOffsetPt offset_pt = [&](bool row_axis, std::uint32_t line) {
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

// Moves the cells and the line geometry of `target` through `edit`, with what hangs off them: extension ranges,
// drawing anchors, form controls, OLE objects and slicers.
void apply_physical_move(Workbook& wb, Sheet& target, DefinedNameTable& defined_names, std::size_t sheet_index,
                         const StructuralEdit& edit, bool& names_changed) {
  const std::uint32_t origin = edit.index;
  const std::uint32_t count = edit.count;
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
    std::vector<std::uint32_t> removed_objects = io::deleted_cell_objects(target.raw_extensions(), edit);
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
    if (std::find(after.begin(), after.end(), key) == after.end()) {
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

// The names whose readers' dependencies the edit changes other than by the cell rule, judged on the bodies before
// the rewrite: a body with a sheet-unqualified reference (it resolves against each reader's sheet) or one whose
// references do not all translate.
std::vector<eval::NameRefKey> reshaped_names(const Workbook& wb, const DefinedNameTable& names, std::size_t sheet_index,
                                             const StructuralEdit& edit) {
  std::vector<eval::NameRefKey> keys;
  const DefinedNameTable::BodyReadScope reading(names);
  for (const DefinedName& entry : names.entries()) {
    const parser::AstNode* root = names.parsed_body(entry, &eval::parse_name_body);
    if (root != nullptr && !eval::references_translate(*root, std::nullopt, sheet_index, edit, wb)) {
      keys.push_back(name_ref_key(entry));
    }
  }
  return keys;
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
  // A table the edit deleted whole takes its slicers and their caches with it.
  for (std::size_t i = 0; i < wb.tables().size(); ++i) {
    const TableMetadata& table = wb.tables()[i];
    if (table.sheet_index == sheet_index && table.ref != table_refs_before[i] &&
        !parse_a1_rectangle(table.ref).has_value() &&
        erase_slicer_cache_names(defined_names, remove_table_slicers_locked(wb, table.id))) {
      names_changed = true;
    }
  }
  const std::vector<std::string> changed_tables =
      update_tables_for_row_col_edit(wb, wb.mutable_tables(), target, sheet_index, table_refs_before, mutator, edit,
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

// Validations a whole-line edit re-adjusts per piece, as Excel saves them. The
// edit line cuts each range into pieces; a piece's formula is the validation's
// formula as the piece's first cell sees it after the edit. A reference with an
// absolute column and a relative row cuts per cell under a row edit; under a
// column edit every piece is cut at the edit line only; the per-cell runs are
// found from the reference offsets, not by visiting cells. A validation the edit
// cannot touch keeps the whole-line handling, which gives the same text.
// Not yet covered, kept as before: a multi-line or band edit, a single cell, a
// range reaching the sheet's far edge, a reference absolute along the edit,
// names, other-sheet, whole-line or structured references.
class CfRefScan final : public parser::RefTransform {
 public:
  CfRefScan(bool row_axis, std::uint32_t anchor_along) noexcept : row_axis_(row_axis), anchor_along_(anchor_along) {}

  std::optional<parser::Reference> apply(const parser::Reference& ref) const override {
    if (!ref.sheet.empty() || ref.is_full_col || ref.is_full_row || (row_axis_ ? ref.row_abs : ref.col_abs)) {
      covered_ = false;
      return ref;
    }
    const std::int64_t offset =
        static_cast<std::int64_t>(row_axis_ ? ref.row : ref.col) - static_cast<std::int64_t>(anchor_along_);
    if (std::find(offsets_.begin(), offsets_.end(), offset) == offsets_.end()) {
      offsets_.push_back(offset);
    }
    per_cell_ = per_cell_ || (row_axis_ && ref.col_abs);
    return ref;
  }
  std::optional<Ref3DSheetSpan> apply_ref3d_span(std::string_view begin, std::string_view end) const override {
    covered_ = false;
    return Ref3DSheetSpan{begin, end};
  }
  std::optional<parser::StructuredRefTarget> apply_structured_ref(std::string_view table,
                                                                  std::string_view /*column*/) const override {
    covered_ = false;
    return parser::StructuredRefTarget{table, {}};
  }
  const parser::AstNode* apply_external_ref(const parser::AstNode& node, Arena& /*arena*/) const override {
    covered_ = false;
    return &node;
  }
  std::optional<NameRespell> apply_name(std::string_view /*sheet*/, std::string_view /*name*/) const override {
    covered_ = false;
    return std::nullopt;
  }

  bool covered() const noexcept { return covered_; }
  bool per_cell() const noexcept { return per_cell_; }
  // Each distinct reference's offset from the anchor along the edit axis.
  const std::vector<std::int64_t>& offsets() const noexcept { return offsets_; }

 private:
  bool row_axis_;
  std::uint32_t anchor_along_;
  mutable bool covered_ = true;
  mutable bool per_cell_ = false;
  mutable std::vector<std::int64_t> offsets_;
};

// One of a rule's formulas, parsed once; a re-adjusted text keeps the written
// spelling while no reference in it moves.
struct CfFormula {
  std::string_view written;  // the rule's own text, which outlives the parse
  bool equals = false;
  const parser::AstNode* root = nullptr;
};

// `texts` parsed into `arena`; nothing when one does not parse.
std::optional<std::vector<CfFormula>> piece_formulas(const std::vector<std::string_view>& texts, Arena& arena) {
  std::vector<CfFormula> out;
  for (const std::string_view text : texts) {
    CfFormula formula;
    formula.written = text;
    const std::string_view body = strip_formula_prefix(formula.written);
    formula.equals = body.size() != formula.written.size();
    formula.root = body.empty() ? nullptr : parser::parse_strict(body, arena);
    if (formula.root == nullptr) {
      return std::nullopt;
    }
    out.push_back(formula);
  }
  return out;
}

// The rule's formulas, formula1 then formula2 when present.
std::optional<std::vector<CfFormula>> cf_rule_formulas(const cf::CFRule& rule, Arena& arena) {
  std::vector<std::string_view> texts;
  for (const std::optional<std::string>* f : {&rule.formula1, &rule.formula2}) {
    if (f->has_value()) {
      texts.push_back(**f);
    }
  }
  return piece_formulas(texts, arena);
}

// The validation's formulas, formula1 then formula2 when set.
std::optional<std::vector<CfFormula>> dv_formulas(const DataValidation& dv, Arena& arena) {
  std::vector<std::string_view> texts{dv.formula1};
  if (!dv.formula2.empty()) {
    texts.push_back(dv.formula2);
  }
  return piece_formulas(texts, arena);
}

// `trees` moved from `from` to `to`, as a copy moves relative references; nothing when a shift fails.
std::optional<std::vector<const parser::AstNode*>> cf_trees_moved(const std::vector<const parser::AstNode*>& trees,
                                                                  CellAddress from, CellAddress to, Arena& arena) {
  const parser::CopyTransform copy(static_cast<std::int32_t>(to.row) - static_cast<std::int32_t>(from.row),
                                   static_cast<std::int32_t>(to.col) - static_cast<std::int32_t>(from.col));
  std::vector<const parser::AstNode*> out;
  for (const parser::AstNode* tree : trees) {
    const parser::AstNode* moved = parser::shift_refs(*tree, arena, copy);
    if (moved == nullptr) {
      return std::nullopt;
    }
    out.push_back(moved);
  }
  return out;
}

// The relative form of `trees` written at `at`, comparable across cells.
std::string cf_trees_form(const std::vector<const parser::AstNode*>& trees, CellAddress at) {
  std::string key;
  for (const parser::AstNode* tree : trees) {
    key += parser::format_formula_r1c1(*tree, at.row, at.col);
    key.push_back('\x1f');
  }
  return key;
}

// The text of `tree`, a re-adjustment of `formula`: its spelling while nothing moved.
std::string cf_formula_text(const CfFormula& formula, const parser::AstNode* tree) {
  if (tree == formula.root) {
    return std::string(formula.written);
  }
  std::string text = formula.equals ? "=" : "";
  text += parser::format_formula(*tree);
  return text;
}

struct CfPiece {
  std::uint32_t along_first;  // after the edit
  std::uint32_t along_last;
  std::uint32_t cross_first;
  std::uint32_t cross_last;
  std::vector<const parser::AstNode*> trees;  // after the edit, as written at the piece's first cell
  std::string form;
  bool whole = false;  // the whole of a range the edit does not cut
};

cf::CFCellRange cf_piece_range(const CfPiece& piece, bool row_axis) {
  return row_axis ? cf::CFCellRange{CellAddress{piece.along_first, piece.cross_first},
                                    CellAddress{piece.along_last, piece.cross_last}}
                  : cf::CFCellRange{CellAddress{piece.cross_first, piece.along_first},
                                    CellAddress{piece.cross_last, piece.along_last}};
}

// Adjacent ranges along the edit axis with one perpendicular extent join.
std::vector<cf::CFCellRange> cf_joined_ranges(const std::vector<const CfPiece*>& pieces, bool row_axis) {
  std::vector<CfPiece> joined;
  for (const CfPiece* piece : pieces) {
    if (!joined.empty() && joined.back().cross_first == piece->cross_first &&
        joined.back().cross_last == piece->cross_last && joined.back().along_last + 1U == piece->along_first) {
      joined.back().along_last = piece->along_last;
    } else {
      joined.push_back(*piece);
    }
  }
  std::vector<cf::CFCellRange> out;
  for (const CfPiece& piece : joined) {
    out.push_back(cf_piece_range(piece, row_axis));
  }
  return out;
}

// A covered validation's formulas, its form at the anchor, and its pieces after the edit in range order.
struct CfFormatPieces {
  std::vector<CfFormula> formulas;
  std::string form;
  std::vector<CfPiece> pieces;
};

// Whether `edit` may cut `sqref` into pieces: it holds more than one cell and stays clear of the sheet's far edge along
// the edit, checked before any formula is parsed.
bool pieces_may_apply(const std::vector<cf::CFCellRange>& sqref, const StructuralEdit& edit) {
  if (sqref.empty() || (sqref.size() == 1U && sqref.front().first == sqref.front().last)) {
    return false;
  }
  const std::uint32_t bound = edit.row_axis ? Sheet::kMaxRows : Sheet::kMaxCols;
  return std::none_of(sqref.begin(), sqref.end(), [&](const cf::CFCellRange& range) {
    return (edit.row_axis ? range.last.row : range.last.col) == bound - 1U;
  });
}

// The pieces of a range list holding `formulas` after `edit`, parsed into `arena`; nothing when the formulas are
// not covered (see above) or the edit cannot touch them, which the whole-line handling then keeps. The caller has
// checked `pieces_may_apply`.
std::optional<CfFormatPieces> edit_pieces(const std::vector<cf::CFCellRange>& sqref,
                                          std::optional<std::vector<CfFormula>> formulas, const StructuralEdit& edit,
                                          const parser::RefTransform& transform, Arena& arena) {
  if (!formulas.has_value()) {
    return std::nullopt;
  }
  const bool row_axis = edit.row_axis;
  const auto along = [row_axis](CellAddress at) { return row_axis ? at.row : at.col; };
  const auto cross = [row_axis](CellAddress at) { return row_axis ? at.col : at.row; };
  const auto cell = [row_axis](std::uint32_t a, std::uint32_t c) {
    return row_axis ? CellAddress{a, c} : CellAddress{c, a};
  };
  const std::uint32_t bound = row_axis ? Sheet::kMaxRows : Sheet::kMaxCols;
  const CellAddress anchor = cf::sqref_anchor(sqref);
  std::vector<const parser::AstNode*> roots;
  CfRefScan scan(row_axis, along(anchor));
  for (const CfFormula& f : *formulas) {
    if (parser::shift_refs(*f.root, arena, scan) == nullptr) {
      return std::nullopt;
    }
    roots.push_back(f.root);
  }
  if (!scan.covered()) {
    return std::nullopt;
  }
  const std::uint32_t idx = edit.index;
  const std::int64_t line = idx;
  // A cell at `a` reads `a + d` for each offset `d`; the edit touches neither when both sit on one side of the line.
  const std::vector<std::int64_t>& offsets = scan.offsets();
  const std::int64_t low =
      std::min<std::int64_t>(0, offsets.empty() ? 0 : *std::min_element(offsets.begin(), offsets.end()));
  const std::int64_t high =
      std::max<std::int64_t>(0, offsets.empty() ? 0 : *std::max_element(offsets.begin(), offsets.end()));
  if (std::all_of(sqref.begin(), sqref.end(), [&](const cf::CFCellRange& range) {
        const std::int64_t a1 = along(range.first);
        const std::int64_t a2 = along(range.last);
        return a2 + high < line || (edit.is_delete ? a1 + low > line : a1 + low >= line && a2 + high + 1 < bound);
      })) {
    return std::nullopt;
  }
  CfFormatPieces out;
  out.form = cf_trees_form(roots, anchor);
  const auto moved = [&](std::uint32_t old) {
    return edit.is_delete ? old - (old > idx ? 1U : 0U) : old + (old >= idx ? 1U : 0U);
  };
  // The formulas as the old cell `at` sees them after the edit, and their form there.
  const auto seen_from = [&](CellAddress at, CfPiece& piece) {
    std::optional<std::vector<const parser::AstNode*>> copied = cf_trees_moved(roots, anchor, at, arena);
    if (!copied.has_value() || moved(along(at)) >= bound) {
      return false;
    }
    for (const parser::AstNode*& tree : *copied) {
      tree = parser::shift_refs(*tree, arena, transform);
      if (tree == nullptr) {
        return false;
      }
    }
    piece.form = cf_trees_form(*copied, cell(moved(along(at)), cross(at)));
    piece.trees = std::move(*copied);
    return true;
  };
  for (const cf::CFCellRange& range : sqref) {
    const std::uint32_t a1 = along(range.first);
    const std::uint32_t a2 = along(range.last);
    const std::size_t range_begin = out.pieces.size();
    std::vector<std::pair<std::uint32_t, std::uint32_t>> spans;
    if (edit.is_delete) {
      if (idx > a1) {
        spans.emplace_back(a1, std::min(a2, idx - 1U));
      }
      if (a2 > idx) {
        spans.emplace_back(std::max(a1, idx + 1U), a2);
      }
    } else if (a1 < idx && idx <= a2) {
      spans.emplace_back(a1, idx - 1U);
      spans.emplace_back(idx, a2);
    } else {
      spans.emplace_back(a1, a2);
    }
    for (const auto& [s, e] : spans) {
      // First old cells of runs sharing a form: the span whole, or under a per-cell cut, also each cell where one
      // reference crosses the line or leaves the sheet.
      std::vector<std::uint32_t> starts{s};
      if (row_axis && scan.per_cell()) {
        for (const std::int64_t d : offsets) {
          for (const std::int64_t c : {line - d, line - d + 1, std::int64_t{bound} - d - 1, std::int64_t{bound} - d}) {
            if (c > s && c <= e) {
              starts.push_back(static_cast<std::uint32_t>(c));
            }
          }
        }
        sort_ascending(starts);
        starts.erase(std::unique(starts.begin(), starts.end()), starts.end());
      }
      const std::size_t span_begin = out.pieces.size();
      for (std::size_t u = 0; u < starts.size(); ++u) {
        const std::uint32_t u1 = starts[u];
        const std::uint32_t u2 = u + 1U < starts.size() ? starts[u + 1U] - 1U : e;
        CfPiece piece{moved(u1), moved(u2), cross(range.first), cross(range.last), {}, {}, false};
        if (!seen_from(cell(u1, cross(range.first)), piece)) {
          return std::nullopt;
        }
        if (!edit.is_delete && u2 + 1U == idx) {
          piece.along_last = idx;
        }
        piece.along_last = std::min(piece.along_last, bound - 1U);
        if (out.pieces.size() > span_begin && out.pieces.back().form == piece.form) {
          out.pieces.back().along_last = piece.along_last;
        } else {
          out.pieces.push_back(std::move(piece));
        }
      }
    }
    const bool cut = edit.is_delete ? a1 <= idx && idx <= a2 : a1 < idx && idx <= a2;
    if (!cut && out.pieces.size() == range_begin + 1U) {
      out.pieces.back().whole = true;
    }
  }
  out.formulas = std::move(*formulas);
  return out;
}

std::vector<cf::CFCellRange> cf_ranges_of(const std::vector<MergeRange>& ranges) {
  std::vector<cf::CFCellRange> out;
  for (const MergeRange& r : ranges) {
    out.push_back(cf::CFCellRange{CellAddress{r.first_row, r.first_col}, CellAddress{r.last_row, r.last_col}});
  }
  return out;
}

std::vector<MergeRange> merge_ranges_of(const std::vector<cf::CFCellRange>& ranges) {
  std::vector<MergeRange> out;
  for (const cf::CFCellRange& r : ranges) {
    out.push_back(MergeRange{r.first.row, r.first.col, r.last.row, r.last.col});
  }
  return out;
}

// The pieces of validation `dv` over `ranges` after `edit`.
std::optional<CfFormatPieces> dv_pieces(const DataValidation& dv, const std::vector<cf::CFCellRange>& ranges,
                                        const StructuralEdit& edit, const parser::RefTransform& transform,
                                        Arena& arena) {
  if (dv.formula1.empty() || !pieces_may_apply(ranges, edit)) {
    return std::nullopt;
  }
  return edit_pieces(ranges, dv_formulas(dv, arena), edit, transform, arena);
}

// The texts of `found`'s formulas for a piece group over `ranges` led by `first`, written at the group's anchor.
std::optional<std::vector<std::string>> piece_formula_texts(const CfFormatPieces& found,
                                                            const std::vector<cf::CFCellRange>& ranges,
                                                            const CfPiece& first, bool row_axis, Arena& arena) {
  std::optional<std::vector<const parser::AstNode*>> trees =
      cf_trees_moved(first.trees, cf_piece_range(first, row_axis).first, cf::sqref_anchor(ranges), arena);
  if (!trees.has_value()) {
    return std::nullopt;
  }
  std::vector<std::string> out;
  for (std::size_t i = 0; i < found.formulas.size() && i < trees->size(); ++i) {
    out.push_back(cf_formula_text(found.formulas[i], (*trees)[i]));
  }
  return out;
}

// The pieces that keep the original form, and the changed ones grouped by form in document order.
struct PieceGroups {
  std::vector<const CfPiece*> kept;
  std::vector<std::vector<const CfPiece*>> changed;
};

PieceGroups group_pieces(const CfFormatPieces& found) {
  PieceGroups out;
  const bool changed =
      std::any_of(found.pieces.begin(), found.pieces.end(), [&](const CfPiece& p) { return p.form != found.form; });
  for (const CfPiece& piece : found.pieces) {
    if (!changed || piece.form == found.form) {
      out.kept.push_back(&piece);
      continue;
    }
    auto group = std::find_if(out.changed.begin(), out.changed.end(),
                              [&](const auto& g) { return g.front()->form == piece.form; });
    if (group == out.changed.end()) {
      out.changed.push_back(std::vector<const CfPiece*>{&piece});
    } else {
      group->push_back(&piece);
    }
  }
  return out;
}

// A split validation's kept pieces with the ranges the edit did not cut first, in their place, then the kept pieces
// of cut ranges.
std::vector<const CfPiece*> uncut_first(const PieceGroups& groups) {
  if (groups.changed.empty()) {
    return groups.kept;
  }
  std::vector<const CfPiece*> kept;
  for (const bool whole : {true, false}) {
    std::copy_if(groups.kept.begin(), groups.kept.end(), std::back_inserter(kept),
                 [whole](const CfPiece* piece) { return piece->whole == whole; });
  }
  return kept;
}

// Conditional formats under a whole-line insert or delete, as Excel saves them: each range of a rule is dropped,
// kept, re-expressed, or cut into pieces re-created as new rules. Re-created rules take the next free priorities
// above the book's highest and join an equal rule from the same source.
// Not covered, kept as before: a band or multi-line edit, a rule of another type or with x14 data, names, other-sheet,
// whole-line or structured references, a range over the whole edit axis.

// One part of a reference corner: a line when absolute, else an offset from the cell the rule is read at.
struct CfRefPart {
  bool absolute = false;
  std::int64_t value = 0;
};

bool operator==(const CfRefPart& a, const CfRefPart& b) noexcept {
  return a.absolute == b.absolute && a.value == b.value;
}

// A reference of a rule's formula, free of the cell it is read at. A reference whose target the edit deletes is
// written #REF!; in a cut piece that changes the formula, in a kept range it does not.
struct CfRef {
  CfRefPart part[2][2];  // per corner: the row, then the column
  bool area = false;
  bool deleted = false;  // written #REF! and compared as such
  bool lost = false;     // written #REF!, the formula still counting as unchanged
};

bool operator==(const CfRef& a, const CfRef& b) noexcept {
  for (int k = 0; k < 2; ++k) {
    for (int x = 0; x < 2; ++x) {
      if (!(a.part[k][x] == b.part[k][x])) {
        return false;
      }
    }
  }
  return a.area == b.area && a.deleted == b.deleted;
}

using CfShape = std::vector<CfRef>;     // one formula's references in written order
using CfShapes = std::vector<CfShape>;  // a rule list's formulas in order

// A total order on rule lists' references, zero exactly when they compare equal.
int cf_shapes_compare(const CfShapes& a, const CfShapes& b) noexcept {
  const auto three_way = [](auto x, auto y) { return x < y ? -1 : y < x ? 1 : 0; };
  if (const int c = three_way(a.size(), b.size())) {
    return c;
  }
  for (std::size_t i = 0; i < a.size(); ++i) {
    if (const int c = three_way(a[i].size(), b[i].size())) {
      return c;
    }
    for (std::size_t j = 0; j < a[i].size(); ++j) {
      const CfRef& x = a[i][j];
      const CfRef& y = b[i][j];
      for (int k = 0; k < 2; ++k) {
        for (int p = 0; p < 2; ++p) {
          if (const int c = three_way(x.part[k][p].absolute, y.part[k][p].absolute)) {
            return c;
          }
          if (const int c = three_way(x.part[k][p].value, y.part[k][p].value)) {
            return c;
          }
        }
      }
      if (const int c = three_way(x.area, y.area)) {
        return c;
      }
      if (const int c = three_way(x.deleted, y.deleted)) {
        return c;
      }
    }
  }
  return 0;
}
using CfSpan = std::pair<std::int64_t, std::int64_t>;
using CfGroup = std::vector<cf::CFCellRange>;

// A whole-line edit in lines along its axis.
struct CfLineEdit {
  bool del = false;
  int axis = 0;  // 0 rows, 1 columns
  std::int64_t lo = 0;
  std::int64_t hi = 0;
  std::int64_t n = 0;
  std::int64_t last = 0;        // the sheet's last line along the axis
  std::int64_t cross_last = 0;  // and across it
  std::int64_t moving = 0;      // the first line that moves
  std::int64_t shift = 0;
};

CfLineEdit cf_line_edit(const StructuralEdit& edit) {
  CfLineEdit e;
  e.del = edit.is_delete;
  e.axis = edit.row_axis ? 0 : 1;
  e.lo = edit.index;
  e.n = edit.count;
  e.hi = e.lo + e.n - 1;
  e.last = static_cast<std::int64_t>(edit.row_axis ? Sheet::kMaxRows : Sheet::kMaxCols) - 1;
  e.cross_last = static_cast<std::int64_t>(edit.row_axis ? Sheet::kMaxCols : Sheet::kMaxRows) - 1;
  e.moving = e.del ? e.hi + 1 : e.lo;
  e.shift = e.del ? -e.n : e.n;
  return e;
}

// Line `v` after the edit; nothing when deleted or pushed off the sheet.
std::optional<std::int64_t> cf_line_after(std::int64_t v, const CfLineEdit& e) {
  if (v < e.lo) {
    return v;
  }
  if (e.del) {
    return v <= e.hi ? std::nullopt : std::optional<std::int64_t>(v - e.n);
  }
  return v + e.n <= e.last ? std::optional<std::int64_t>(v + e.n) : std::nullopt;
}

// Lines `[a, b]` after the edit: shortened by a delete, grown by an insert inside them, cut at the sheet's last line;
// nothing when deleted whole or pushed off the sheet entirely.
std::optional<CfSpan> cf_span_after(std::int64_t a, std::int64_t b, const CfLineEdit& e) {
  if (b < e.lo) {
    return CfSpan{a, b};
  }
  if (e.del) {
    if (a > e.hi) {
      return CfSpan{a - e.n, b - e.n};
    }
    if (e.lo <= a && b <= e.hi) {
      return std::nullopt;
    }
    return CfSpan{a < e.lo ? a : e.lo, b > e.hi ? b - e.n : e.lo - 1};
  }
  if (a >= e.lo) {
    return a + e.n <= e.last ? std::optional<CfSpan>(CfSpan{a + e.n, std::min(b + e.n, e.last)}) : std::nullopt;
  }
  return CfSpan{a, std::min(b + e.n, e.last)};
}

CfSpan cf_along(const cf::CFCellRange& t, int axis) {
  return axis == 0 ? CfSpan{t.first.row, t.last.row} : CfSpan{t.first.col, t.last.col};
}

cf::CFCellRange cf_with_along(cf::CFCellRange t, int axis, std::int64_t a, std::int64_t b) {
  (axis == 0 ? t.first.row : t.first.col) = static_cast<std::uint32_t>(a);
  (axis == 0 ? t.last.row : t.last.col) = static_cast<std::uint32_t>(b);
  return t;
}

std::optional<cf::CFCellRange> cf_range_after(const cf::CFCellRange& t, const CfLineEdit& e) {
  const CfSpan s = cf_along(t, e.axis);
  const std::optional<CfSpan> out = cf_span_after(s.first, s.second, e);
  if (!out.has_value()) {
    return std::nullopt;
  }
  return cf_with_along(t, e.axis, out->first, out->second);
}

// A range ending right above an insert grows over the inserted lines.
cf::CFCellRange cf_grown_over_insert(const cf::CFCellRange& t, const CfLineEdit& e) {
  const CfSpan s = cf_along(t, e.axis);
  if (e.del || s.second + 1 != e.lo) {
    return t;
  }
  return cf_with_along(t, e.axis, s.first, std::min(s.second + e.n, e.last));
}

// A rule's references as written at `anchor`, in the order the formula walk meets them; whether every one is a plain
// reference to this sheet.
class CfShapeScan final : public parser::RefTransform {
 public:
  explicit CfShapeScan(CellAddress anchor) noexcept : anchor_(anchor) {}

  std::optional<parser::Reference> apply(const parser::Reference& ref) const override {
    if (plain(ref)) {
      CfRef out;
      out.part[0][0] = part(ref.row_abs, ref.row, anchor_.row);
      out.part[0][1] = part(ref.col_abs, ref.col, anchor_.col);
      out.part[1][0] = out.part[0][0];
      out.part[1][1] = out.part[0][1];
      shape_.push_back(out);
    }
    return ref;
  }
  std::optional<std::pair<parser::Reference, parser::Reference>> apply_range(
      const parser::Reference& lhs, const parser::Reference& rhs) const override {
    if (plain(lhs) && plain(rhs)) {
      CfRef out;
      out.area = true;
      out.part[0][0] = part(lhs.row_abs, lhs.row, anchor_.row);
      out.part[0][1] = part(lhs.col_abs, lhs.col, anchor_.col);
      out.part[1][0] = part(rhs.row_abs, rhs.row, anchor_.row);
      out.part[1][1] = part(rhs.col_abs, rhs.col, anchor_.col);
      shape_.push_back(out);
    }
    return std::make_pair(lhs, rhs);
  }
  std::optional<Ref3DSheetSpan> apply_ref3d_span(std::string_view begin, std::string_view end) const override {
    covered_ = false;
    return Ref3DSheetSpan{begin, end};
  }
  std::optional<parser::StructuredRefTarget> apply_structured_ref(std::string_view table,
                                                                  std::string_view /*column*/) const override {
    covered_ = false;
    return parser::StructuredRefTarget{table, {}};
  }
  const parser::AstNode* apply_external_ref(const parser::AstNode& node, Arena& /*arena*/) const override {
    covered_ = false;
    return &node;
  }
  std::optional<NameRespell> apply_name(std::string_view /*sheet*/, std::string_view /*name*/) const override {
    covered_ = false;
    return std::nullopt;
  }

  bool covered() const noexcept { return covered_; }
  CfShape take() { return std::move(shape_); }

 private:
  bool plain(const parser::Reference& ref) const noexcept {
    if (!ref.sheet.empty() || ref.is_full_col || ref.is_full_row) {
      covered_ = false;
    }
    return covered_;
  }
  static CfRefPart part(bool absolute, std::uint32_t at, std::uint32_t anchor) noexcept {
    return CfRefPart{absolute, absolute ? std::int64_t{at} : std::int64_t{at} - std::int64_t{anchor}};
  }

  CellAddress anchor_;
  mutable bool covered_ = true;
  mutable CfShape shape_;
};

// Writes a rule's references read at `at`, in the order the scan met them; a deleted target or one off the sheet is
// written #REF!.
class CfShapeWrite final : public parser::RefTransform {
 public:
  CfShapeWrite(const CfShape& shape, CellAddress at, const CfLineEdit& e) noexcept : shape_(shape), at_(at), e_(e) {}

  std::optional<parser::Reference> apply(const parser::Reference& ref) const override {
    const CfRef* r = next();
    if (r == nullptr) {
      return ref;
    }
    parser::Reference out = ref;
    return place(out, *r, 0) ? std::optional<parser::Reference>(out) : std::nullopt;
  }
  std::optional<std::pair<parser::Reference, parser::Reference>> apply_range(
      const parser::Reference& lhs, const parser::Reference& rhs) const override {
    const CfRef* r = next();
    if (r == nullptr) {
      return std::make_pair(lhs, rhs);
    }
    std::pair<parser::Reference, parser::Reference> out{lhs, rhs};
    if (!place(out.first, *r, 0) || !place(out.second, *r, 1)) {
      return std::nullopt;
    }
    return out;
  }

 private:
  const CfRef* next() const noexcept { return index_ < shape_.size() ? &shape_[index_++] : nullptr; }
  bool place(parser::Reference& out, const CfRef& r, int corner) const noexcept {
    if (r.deleted || r.lost) {
      return false;
    }
    const CfRefPart& row = r.part[corner][0];
    const CfRefPart& col = r.part[corner][1];
    const std::int64_t rows_last = e_.axis == 0 ? e_.last : e_.cross_last;
    const std::int64_t cols_last = e_.axis == 0 ? e_.cross_last : e_.last;
    const std::int64_t row_at = row.absolute ? row.value : std::int64_t{at_.row} + row.value;
    const std::int64_t col_at = col.absolute ? col.value : std::int64_t{at_.col} + col.value;
    if (row_at < 0 || row_at > rows_last || col_at < 0 || col_at > cols_last) {
      return false;
    }
    out.row = static_cast<std::uint32_t>(row_at);
    out.col = static_cast<std::uint32_t>(col_at);
    return true;
  }

  const CfShape& shape_;
  CellAddress at_;
  const CfLineEdit& e_;
  mutable std::size_t index_ = 0;
};

// `shapes` read at cell `from` before the edit, their targets moved through it, read again at `to` after it. A target
// the edit deletes is marked deleted when `deleted_changes`, else lost.
CfShapes cf_reexpressed(const CfShapes& shapes, CellAddress from, CellAddress to, const CfLineEdit& e,
                        bool deleted_changes) {
  const std::int64_t from_at[2] = {from.row, from.col};
  const std::int64_t to_at[2] = {to.row, to.col};
  const int ax = e.axis;
  CfShapes out = shapes;
  for (CfShape& shape : out) {
    for (CfRef& ref : shape) {
      if (ref.deleted) {
        continue;
      }
      std::int64_t target[2][2];
      for (int k = 0; k < 2; ++k) {
        for (int x = 0; x < 2; ++x) {
          target[k][x] = ref.part[k][x].absolute ? ref.part[k][x].value : from_at[x] + ref.part[k][x].value;
        }
      }
      std::optional<CfSpan> moved;
      if (!ref.area) {
        if (const std::optional<std::int64_t> v = cf_line_after(target[0][ax], e)) {
          moved = CfSpan{*v, *v};
        }
      } else {
        const std::int64_t a = target[0][ax];
        const std::int64_t b = target[1][ax];
        if (const std::optional<CfSpan> s = cf_span_after(std::min(a, b), std::max(a, b), e)) {
          moved = a <= b ? *s : CfSpan{s->second, s->first};
        }
      }
      if (!moved.has_value()) {
        if (deleted_changes) {
          ref = CfRef{};
          ref.deleted = true;
        } else {
          ref.lost = true;
        }
        continue;
      }
      target[0][ax] = moved->first;
      target[1][ax] = moved->second;
      for (int k = 0; k < 2; ++k) {
        for (int x = 0; x < 2; ++x) {
          CfRefPart& p = ref.part[k][x];
          p.value = p.absolute ? target[k][x] : target[k][x] - to_at[x];
        }
      }
    }
  }
  return out;
}

// Marks in `into` the references `from` lost.
void cf_take_lost(CfShapes& into, const CfShapes& from) {
  for (std::size_t i = 0; i < into.size() && i < from.size(); ++i) {
    for (std::size_t j = 0; j < into[i].size() && j < from[i].size(); ++j) {
      into[i][j].lost = into[i][j].lost || from[i][j].lost;
    }
  }
}

// What a rule's references reach from one of its ranges, along the edit axis: an end relative along it spreads over
// the range.
struct CfReach {
  int count = 0;
  bool relative_along_offset = false;  // one not on the cell's own line
  std::optional<CfSpan> relative;      // the lines reached by references with a relative part
  std::optional<CfSpan> absolute;      // and by references with an absolute part
};

void cf_widen(std::optional<CfSpan>& reach, CfSpan s) {
  reach = reach.has_value() ? CfSpan{std::min(reach->first, s.first), std::max(reach->second, s.second)} : s;
}

CfReach cf_reach(const CfShapes& shapes, const cf::CFCellRange& range, const CfLineEdit& e) {
  const int ax = e.axis;
  const CfSpan own = cf_along(range, ax);
  CfReach out;
  for (const CfShape& shape : shapes) {
    for (const CfRef& ref : shape) {
      ++out.count;
      bool any_relative = false;
      bool any_absolute = false;
      for (int k = 0; k < 2; ++k) {
        for (int x = 0; x < 2; ++x) {
          (ref.part[k][x].absolute ? any_absolute : any_relative) = true;
        }
      }
      // A relative reference to the cell itself reaches nothing.
      if (!any_absolute && !ref.area && ref.part[0][0].value == 0 && ref.part[0][1].value == 0) {
        continue;
      }
      for (int k = 0; k < 2; ++k) {
        if (!ref.part[k][ax].absolute && ref.part[k][ax].value != 0) {
          out.relative_along_offset = true;
        }
      }
      const CfRefPart& p1 = ref.part[0][ax];
      const CfRefPart& p2 = ref.part[1][ax];
      const std::int64_t v1 = p1.absolute ? p1.value : own.first + p1.value;
      const std::int64_t v2 = p2.absolute ? p2.value : own.second + p2.value;
      const CfSpan ext{std::min(v1, v2), std::max(v1, v2)};
      if (any_relative) {
        cf_widen(out.relative, ext);
      }
      if (any_absolute) {
        cf_widen(out.absolute, ext);
      }
    }
  }
  return out;
}

// Where lines sit against the lines the edit moves: all among them, all before them, or across the first of them.
enum class CfLinePlace : std::uint8_t { kMoving, kBefore, kAcross };

CfLinePlace cf_line_place(CfSpan s, const CfLineEdit& e) {
  return s.first >= e.moving ? CfLinePlace::kMoving : s.second < e.moving ? CfLinePlace::kBefore : CfLinePlace::kAcross;
}

// Whether a reference reaches the sheet's far edge under a delete, or an insert pushes it past it.
bool cf_reach_leaves_sheet(const CfReach& reach, const CfLineEdit& e) {
  for (const std::optional<CfSpan>* r : {&reach.relative, &reach.absolute}) {
    if (r->has_value() && (e.del ? (*r)->second >= e.last : (*r)->second >= e.moving && (*r)->second + e.n > e.last)) {
      return true;
    }
  }
  return false;
}

// Whether a delete re-expresses a rule with one reference: its target starts before the deleted lines and ends past
// the first moving line, or under a column edit at it.
bool cf_single_reference_spans_delete(const CfReach& reach, const CfLineEdit& e) {
  const std::optional<CfSpan>& b = reach.absolute.has_value() ? reach.absolute : reach.relative;
  if (!b.has_value() || (e.axis == 0 ? b->second <= e.moving : b->second < e.moving)) {
    return false;
  }
  return b->first < e.moving + e.shift;
}

// What the edit does to one range of a rule.
enum class CfRangeOutcome : std::uint8_t {
  kKept,         // the range moves with its lines and keeps the rule's formula unchecked
  kReexpressed,  // the rule's formula is read again at the range's first cell
  kCut,          // the range is cut into pieces re-created as new rules
};

// A range across the moving lines, or one whose references reach across them, is cut unless only an insert touches
// it; a range whose references all move with it keeps its rule; the rest is re-expressed. A range among the moving
// lines whose relative references stay among them is re-expressed rather than cut.
CfRangeOutcome cf_range_outcome(const cf::CFCellRange& range, const CfShapes& shapes, const CfLineEdit& e) {
  const CfReach reach = cf_reach(shapes, range, e);
  const CfSpan own_lines = cf_along(range, e.axis);
  const CfLinePlace own = cf_line_place(own_lines, e);
  // A delete counts a reach before the moving lines that touches the deleted lines or the first moving one as across.
  const auto place_of = [&](const std::optional<CfSpan>& r, CfLinePlace none) {
    if (!r.has_value()) {
      return none;
    }
    const CfLinePlace p = cf_line_place(*r, e);
    return e.del && p == CfLinePlace::kBefore && r->first <= e.hi + 1 && r->second >= e.lo ? CfLinePlace::kAcross : p;
  };
  CfRangeOutcome out;
  if (own == CfLinePlace::kAcross) {
    out = reach.relative_along_offset || e.del ? CfRangeOutcome::kCut : CfRangeOutcome::kReexpressed;
  } else if (cf_reach_leaves_sheet(reach, e)) {
    out = CfRangeOutcome::kCut;
  } else {
    const CfLinePlace relative = place_of(reach.relative, own);
    const CfLinePlace absolute = place_of(reach.absolute, CfLinePlace::kBefore);
    if (relative == CfLinePlace::kAcross || absolute == CfLinePlace::kAcross) {
      if (reach.relative_along_offset && own_lines.first != own_lines.second) {
        out = CfRangeOutcome::kCut;
      } else if (!e.del || (reach.count == 1 && cf_single_reference_spans_delete(reach, e))) {
        out = CfRangeOutcome::kReexpressed;
      } else {
        out = CfRangeOutcome::kCut;
      }
    } else {
      out = absolute == CfLinePlace::kBefore && relative == own ? CfRangeOutcome::kKept : CfRangeOutcome::kReexpressed;
    }
  }
  if (out == CfRangeOutcome::kCut && own == CfLinePlace::kMoving &&
      !(reach.relative.has_value() && reach.relative->second >= e.moving)) {
    out = CfRangeOutcome::kReexpressed;
  }
  return out;
}

// The part of `group` before line `at`, and the part from it on.
std::pair<CfGroup, CfGroup> cf_cut_at(const CfGroup& group, std::int64_t at, int axis) {
  std::pair<CfGroup, CfGroup> out;
  for (const cf::CFCellRange& t : group) {
    const CfSpan s = cf_along(t, axis);
    if (s.second < at) {
      out.first.push_back(t);
    } else if (s.first >= at) {
      out.second.push_back(t);
    } else {
      out.first.push_back(cf_with_along(t, axis, s.first, at - 1));
      out.second.push_back(cf_with_along(t, axis, at, s.second));
    }
  }
  return out;
}

// The lines of `range` whose whole target under `ref` lies in `[lo, hi]`.
std::optional<CfSpan> cf_lines_targeting(const CfRef& ref, const cf::CFCellRange& range, int axis, CfSpan within) {
  const CfSpan own = cf_along(range, axis);
  const CfRefPart& p1 = ref.part[0][axis];
  const CfRefPart& p2 = ref.part[1][axis];
  std::int64_t a = own.first;
  std::int64_t b = own.second;
  if (p1.absolute) {
    if (p1.value < within.first) {
      return std::nullopt;
    }
  } else {
    a = std::max(a, within.first - p1.value);
  }
  if (p2.absolute) {
    if (p2.value > within.second) {
      return std::nullopt;
    }
  } else {
    b = std::min(b, within.second - p2.value);
  }
  return a <= b ? std::optional<CfSpan>(CfSpan{a, b}) : std::nullopt;
}

// `group` without lines `lines`.
CfGroup cf_without_lines(const CfGroup& group, CfSpan lines, int axis) {
  CfGroup out;
  for (const cf::CFCellRange& t : group) {
    const CfSpan s = cf_along(t, axis);
    if (s.second < lines.first || s.first > lines.second) {
      out.push_back(t);
      continue;
    }
    if (s.first < lines.first) {
      out.push_back(cf_with_along(t, axis, s.first, lines.first - 1));
    }
    if (s.second > lines.second) {
      out.push_back(cf_with_along(t, axis, lines.second + 1, s.second));
    }
  }
  return out;
}

// Moves lines `lines` of group `index` into a new group after the others; false when they are none or all of it.
bool cf_split_off(std::vector<CfGroup>& groups, std::size_t index, CfSpan lines, int axis) {
  CfGroup inside;
  CfGroup rest;
  for (const cf::CFCellRange& t : groups[index]) {
    const CfSpan s = cf_along(t, axis);
    const std::int64_t lo = std::max(s.first, lines.first);
    const std::int64_t hi = std::min(s.second, lines.second);
    if (lo > hi) {
      rest.push_back(t);
      continue;
    }
    inside.push_back(cf_with_along(t, axis, lo, hi));
    if (s.first < lo) {
      rest.push_back(cf_with_along(t, axis, s.first, lo - 1));
    }
    if (hi < s.second) {
      rest.push_back(cf_with_along(t, axis, hi + 1, s.second));
    }
  }
  if (inside.empty() || rest.empty()) {
    return false;
  }
  groups[index] = std::move(rest);
  groups.push_back(std::move(inside));
  return true;
}

// Cuts each group further by where `ref` lands: the cells whose whole target lies among the moving lines become a
// new group, and under a delete so do the cells whose whole target needs a deleted line or the lines the moving ones
// fill. A single cell, a fully absolute reference and a reference to a column left of the cell are not cut per
// reference; such a rule is cut at the edit line only.
void cf_cut_by_reference(std::vector<CfGroup>& groups, CfRef ref, const CfLineEdit& e) {
  const int ax = e.axis;
  const int xa = 1 - ax;
  bool all_absolute = true;
  for (int k = 0; k < 2; ++k) {
    for (int x = 0; x < 2; ++x) {
      all_absolute = all_absolute && ref.part[k][x].absolute;
    }
  }
  if (all_absolute) {
    return;
  }
  // Excel does not cut a rule where a reference to a column left of its cell crosses the edit; such a reference never
  // reaches the moved lines.
  for (int k = 0; k < 2; ++k) {
    CfRefPart& c = ref.part[k][1];
    if (!c.absolute && c.value < 0) {
      c.value += Sheet::kMaxCols;
    }
  }
  const std::int64_t filled_last = e.last + (e.del ? e.shift : 0);
  const std::size_t count = groups.size();
  for (std::size_t gi = 0; gi < count; ++gi) {
    const CfGroup snapshot = groups[gi];
    for (const cf::CFCellRange& t : snapshot) {
      if (t.first == t.last) {
        continue;
      }
      const CfSpan s = cf_along(t, ax);
      const CfRefPart& p1 = ref.part[0][ax];
      const CfRefPart& p2 = ref.part[1][ax];
      const CfSpan target{p1.absolute ? p1.value : s.first + p1.value, p2.absolute ? p2.value : s.second + p2.value};
      if (target.first > target.second) {
        continue;
      }
      const CfSpan cs = cf_along(t, xa);
      const CfRefPart& q1 = ref.part[0][xa];
      const CfRefPart& q2 = ref.part[1][xa];
      const CfSpan cross{q1.absolute ? q1.value : cs.first + q1.value, q2.absolute ? q2.value : cs.second + q2.value};
      if (cross.first > e.cross_last || cross.second < 0) {
        continue;
      }
      std::optional<CfSpan> in_moving;
      if (target.second >= e.moving && target.first <= e.last) {
        in_moving = CfSpan{std::max(target.first, e.moving), std::min(target.second, e.last)};
      }
      if (in_moving == target) {
        continue;
      }
      if (std::find(groups[gi].begin(), groups[gi].end(), t) == groups[gi].end()) {
        continue;
      }
      if (in_moving.has_value()) {
        const std::optional<CfSpan> lines = cf_lines_targeting(ref, t, ax, *in_moving);
        if (lines.has_value() && !cf_split_off(groups, gi, *lines, ax)) {
          continue;
        }
      }
      if (!e.del || target.second < e.lo || target.first > filled_last) {
        continue;
      }
      const CfSpan in_filled{std::max(target.first, e.lo), std::min(target.second, filled_last)};
      std::optional<CfSpan> both;
      if (in_moving.has_value()) {
        const CfSpan i{std::max(in_moving->first, in_filled.first), std::min(in_moving->second, in_filled.second)};
        if (i.first <= i.second) {
          both = i;
        }
      }
      if (both == in_filled) {
        continue;
      }
      const std::optional<CfSpan> band = cf_lines_targeting(ref, t, ax, in_filled);
      if (!band.has_value()) {
        continue;
      }
      CfGroup rest = cf_without_lines(groups[gi], *band, ax);
      if (rest.empty()) {
        continue;
      }
      CfGroup fresh{cf_with_along(t, ax, std::max(s.first, band->first), std::min(s.second, band->second))};
      if (both.has_value()) {
        if (const std::optional<CfSpan> lines = cf_lines_targeting(ref, t, ax, *both)) {
          fresh = cf_without_lines(fresh, *lines, ax);
        }
      }
      if (fresh.empty()) {
        continue;
      }
      groups[gi] = std::move(rest);
      groups.push_back(std::move(fresh));
    }
  }
}

// The pieces a cut range becomes, each with the rule's formula read at its first cell: cut where the lines start
// moving, under a delete also at the deleted lines, then per reference by where its target lands.
std::vector<std::pair<CfGroup, CfShapes>> cf_cut_pieces(const cf::CFCellRange& range, const CfShapes& shapes,
                                                        const CfLineEdit& e) {
  std::vector<CfGroup> groups;
  {
    std::pair<CfGroup, CfGroup> cut = cf_cut_at(CfGroup{range}, e.moving, e.axis);
    for (CfGroup* g : {&cut.first, &cut.second}) {
      if (!g->empty()) {
        groups.push_back(std::move(*g));
      }
    }
  }
  if (e.del) {
    std::vector<CfGroup> kept;
    std::vector<CfGroup> appended;
    for (const CfGroup& g : groups) {
      std::pair<CfGroup, CfGroup> cut = cf_cut_at(g, e.lo, e.axis);
      if (!cut.first.empty() && !cut.second.empty()) {
        kept.push_back(std::move(cut.first));
        appended.push_back(std::move(cut.second));
      } else {
        kept.push_back(cut.first.empty() ? std::move(cut.second) : std::move(cut.first));
      }
    }
    groups = std::move(kept);
    std::move(appended.begin(), appended.end(), std::back_inserter(groups));
  }
  for (const CfShape& shape : shapes) {
    for (const CfRef& ref : shape) {
      cf_cut_by_reference(groups, ref, e);
    }
  }
  std::vector<std::pair<CfGroup, CfShapes>> out;
  for (const CfGroup& g : groups) {
    CfGroup ranges;
    std::optional<CellAddress> from;
    std::optional<CellAddress> to;
    for (const cf::CFCellRange& t : g) {
      if (const std::optional<cf::CFCellRange> after = cf_range_after(t, e)) {
        if (!from.has_value()) {
          from = t.first;
          to = after->first;
        }
        ranges.push_back(cf_grown_over_insert(*after, e));
      }
    }
    if (!ranges.empty()) {
      out.emplace_back(std::move(ranges), cf_reexpressed(shapes, *from, *to, e, true));
    }
  }
  return out;
}

// Whether any two of `ranges` could merge below: one span shared with the other overlapping or touching, or two that
// overlap at all, which covers one holding the other.
bool cf_any_neighbours(const std::vector<cf::CFCellRange>& ranges) {
  const std::uint32_t n = static_cast<std::uint32_t>(ranges.size());
  if (n < 2U) {
    return false;
  }
  for (const cf::CFCellRange& r : ranges) {
    if (r.first.row > r.last.row || r.first.col > r.last.col) {
      return true;
    }
  }
  // Ranges sharing a span across `ax`, in order of their first line along it, touch when one starts by the
  // furthest last line before it plus one.
  for (int ax = 0; ax < 2; ++ax) {
    const auto along = [ax](const CellAddress& c) -> std::uint32_t { return ax == 0 ? c.row : c.col; };
    const auto across = [ax](const CellAddress& c) -> std::uint32_t { return ax == 0 ? c.col : c.row; };
    const auto less = [&](std::uint32_t i, std::uint32_t j) {
      const cf::CFCellRange& a = ranges[i];
      const cf::CFCellRange& b = ranges[j];
      if (across(a.first) != across(b.first)) {
        return across(a.first) < across(b.first);
      }
      if (across(a.last) != across(b.last)) {
        return across(a.last) < across(b.last);
      }
      return along(a.first) < along(b.first);
    };
    std::vector<std::uint32_t> order;
    sorted_index_order(order, n, make_index_less(less));
    std::int64_t reach = 0;
    for (std::uint32_t k = 0; k < n; ++k) {
      const cf::CFCellRange& r = ranges[order[k]];
      const bool same_span = k > 0U && across(r.first) == across(ranges[order[k - 1U]].first) &&
                             across(r.last) == across(ranges[order[k - 1U]].last);
      if (same_span && std::int64_t{along(r.first)} <= reach + 1) {
        return true;
      }
      reach = same_span ? std::max(reach, std::int64_t{along(r.last)}) : std::int64_t{along(r.last)};
    }
  }
  // Two overlapping ranges: sweep down the rows, keeping the ranges still open keyed by first column.
  const auto top_less = [&](std::uint32_t i, std::uint32_t j) { return ranges[i].first.row < ranges[j].first.row; };
  const auto bottom_less = [&](std::uint32_t i, std::uint32_t j) { return ranges[i].last.row < ranges[j].last.row; };
  std::vector<std::uint32_t> by_top;
  std::vector<std::uint32_t> by_bottom;
  sorted_index_order(by_top, n, make_index_less(top_less));
  sorted_index_order(by_bottom, n, make_index_less(bottom_less));
  std::map<std::uint32_t, std::uint32_t> open;
  std::uint32_t closed = 0;
  for (const std::uint32_t i : by_top) {
    const cf::CFCellRange& r = ranges[i];
    while (closed < n && ranges[by_bottom[closed]].last.row < r.first.row) {
      open.erase(ranges[by_bottom[closed]].first.col);
      ++closed;
    }
    const auto next = open.lower_bound(r.first.col);
    if (next != open.end() && next->first <= r.last.col) {
      return true;
    }
    if (next != open.begin() && ranges[std::prev(next)->second].last.col >= r.first.col) {
      return true;
    }
    open.emplace(r.first.col, i);
  }
  return false;
}

// Merges ranges with one row span that overlap or touch across columns, with one column span that do so across rows,
// or where one holds the other, until none remain; the merged range takes the later one's place.
void cf_merge_neighbours(std::vector<cf::CFCellRange>& ranges) {
  if (!cf_any_neighbours(ranges)) {
    return;
  }
  const auto holds = [](const cf::CFCellRange& outer, const cf::CFCellRange& inner) {
    return outer.first.row <= inner.first.row && inner.last.row <= outer.last.row &&
           outer.first.col <= inner.first.col && inner.last.col <= outer.last.col;
  };
  const auto merges = [&](const cf::CFCellRange& a, const cf::CFCellRange& b) {
    const auto near = [](std::int64_t a1, std::int64_t a2, std::int64_t b1, std::int64_t b2) {
      return a1 <= b2 + 1 && a2 >= b1 - 1;
    };
    if (a.first.row == b.first.row && a.last.row == b.last.row &&
        near(a.first.col, a.last.col, b.first.col, b.last.col)) {
      return true;
    }
    if (a.first.col == b.first.col && a.last.col == b.last.col &&
        near(a.first.row, a.last.row, b.first.row, b.last.row)) {
      return true;
    }
    return holds(a, b) || holds(b, a);
  };
  // Live ranges keyed by first row, then first column. A range merging with another overlaps it grown by one line
  // each way, so a lookup scans only the keys within the largest height and width of that box.
  using Key = std::tuple<std::uint32_t, std::uint32_t, std::size_t>;
  const std::size_t n = ranges.size();
  std::set<Key> index;
  std::int64_t tall = 0;
  std::int64_t wide = 0;
  const auto add = [&](std::size_t k) {
    const cf::CFCellRange& r = ranges[k];
    index.emplace(r.first.row, r.first.col, k);
    tall = std::max(tall, std::int64_t{r.last.row} - std::int64_t{r.first.row});
    wide = std::max(wide, std::int64_t{r.last.col} - std::int64_t{r.first.col});
  };
  const auto drop = [&](std::size_t k) { index.erase(Key{ranges[k].first.row, ranges[k].first.col, k}); };
  for (std::size_t k = 0; k < n; ++k) {
    add(k);
  }
  // The last-placed live range other than `i` that merges with it, before `i` when `before`; `n` when none.
  const auto find = [&](std::size_t i, bool before) {
    const cf::CFCellRange& r = ranges[i];
    const std::int64_t r0 = std::int64_t{r.first.row} - 1 - tall;
    const std::int64_t r1 = std::int64_t{r.last.row} + 1;
    const std::int64_t c0 = std::int64_t{r.first.col} - 1 - wide;
    const std::int64_t c1 = std::int64_t{r.last.col} + 1;
    std::size_t best = n;
    auto it = index.lower_bound(Key{static_cast<std::uint32_t>(std::max<std::int64_t>(r0, 0)), 0U, 0U});
    while (it != index.end() && std::int64_t{std::get<0>(*it)} <= r1) {
      const std::uint32_t row = std::get<0>(*it);
      const std::int64_t col = std::get<1>(*it);
      const std::size_t j = std::get<2>(*it);
      if (col < c0) {
        it = index.lower_bound(Key{row, static_cast<std::uint32_t>(c0), 0U});
        continue;
      }
      if (col > c1) {
        it = index.lower_bound(Key{row + 1U, 0U, 0U});
        continue;
      }
      if (j != i && (!before || j < i) && (best == n || j > best) && merges(r, ranges[j])) {
        best = j;
      }
      ++it;
    }
    return best;
  };
  std::vector<bool> alive(n, true);
  for (std::size_t i = n; i-- > 0U;) {
    if (!alive[i]) {
      continue;
    }
    for (std::size_t j = find(i, true); j != n; j = find(i, false)) {
      const cf::CFCellRange& a = ranges[i];
      const cf::CFCellRange& b = ranges[j];
      const cf::CFCellRange grown{CellAddress{std::min(a.first.row, b.first.row), std::min(a.first.col, b.first.col)},
                                  CellAddress{std::max(a.last.row, b.last.row), std::max(a.last.col, b.last.col)}};
      drop(j);
      drop(i);
      alive[j] = false;
      ranges[i] = grown;
      add(i);
    }
  }
  std::size_t kept = 0;
  for (std::size_t k = 0; k < n; ++k) {
    if (alive[k]) {
      ranges[kept++] = ranges[k];
    }
  }
  ranges.resize(kept);
}

// A rule list after the edit: the format's own, or one re-created from it.
struct CfRuleOutcome {
  std::size_t source = 0;  // the format it comes from
  bool recreated = false;
  std::int32_t priority = 0;  // a re-created rule list's first priority
  CfShapes shapes;
  std::vector<cf::CFCellRange> ranges;
};

// A format this path re-adjusts: its formulas, every rule's in order, and their references as written at its anchor.
struct CfTakenFormat {
  std::unique_ptr<Arena> arena;
  std::vector<CfFormula> formulas;
  CfShapes shapes;
};

// `format` read for re-adjusting: expression and cell-value rules with no extension data over ranges that do not span
// the whole edit axis, every reference a plain one to this sheet; nothing otherwise.
std::optional<CfTakenFormat> cf_taken_format(const cf::ConditionalFormat& format, const CfLineEdit& e) {
  if (format.sqref.empty() || format.rules.empty() || format.pivot_scope || format.ext_lst_raw.has_value()) {
    return std::nullopt;
  }
  for (const cf::CFCellRange& range : format.sqref) {
    const CfSpan s = cf_along(range, e.axis);
    if (s.first == 0 && s.second == e.last) {
      return std::nullopt;
    }
  }
  CfTakenFormat out;
  out.arena = std::make_unique<Arena>();
  const CellAddress anchor = cf::sqref_anchor(format.sqref);
  for (const cf::CFRule& rule : format.rules) {
    if ((rule.type != cf::RuleType::Expression && rule.type != cf::RuleType::CellIs) || !rule.id.empty() ||
        rule.ext_lst_raw.has_value() || !rule.formula1.has_value()) {
      return std::nullopt;
    }
    std::optional<std::vector<CfFormula>> formulas = cf_rule_formulas(rule, *out.arena);
    if (!formulas.has_value()) {
      return std::nullopt;
    }
    for (const CfFormula& f : *formulas) {
      CfShapeScan scan(anchor);
      if (parser::shift_refs(*f.root, *out.arena, scan) == nullptr || !scan.covered()) {
        return std::nullopt;
      }
      out.formulas.push_back(f);
      out.shapes.push_back(scan.take());
    }
  }
  return out;
}

// The edited sheet's conditional formats or validations this path re-adjusts,
// taken out of the sheet before the edit and put back after it.
template <typename T>
struct PieceEdit {
  std::vector<bool> taken;     // per item, document order
  std::vector<bool> survives;  // per item left to the sheet's own edit
  std::vector<std::optional<T>> kept;
  std::vector<T> added;  // in the order they are made
};
using CfPieceEdit = PieceEdit<cf::ConditionalFormat>;
using DvPieceEdit = PieceEdit<DataValidation>;

// Whether `edit`, a whole-line delete, removes every range of `ranges`.
bool deleted_whole(const std::vector<cf::CFCellRange>& ranges, const StructuralEdit& edit) {
  const bool row_axis = edit.row_axis;
  return edit.is_delete && std::all_of(ranges.begin(), ranges.end(), [&](const cf::CFCellRange& r) {
           return (row_axis ? r.first.row : r.first.col) >= edit.index &&
                  static_cast<std::uint64_t>(row_axis ? r.last.row : r.last.col) < edit.end();
         });
}

// Takes the items `plan` re-adjusts out of `items`, keeping the rest in order.
template <typename T>
void take_pieced(std::vector<T>& items, const PieceEdit<T>& plan) {
  std::vector<T> rest;
  for (std::size_t i = 0; i < items.size(); ++i) {
    if (!plan.taken[i]) {
      rest.push_back(std::move(items[i]));
    }
  }
  items = std::move(rest);
}

// The priorities re-created rules take, from one past the book's highest; read from the book on first use.
class CfPriorities {
 public:
  explicit CfPriorities(const std::vector<Sheet>& sheets) noexcept : sheets_(sheets) {}

  // The first of `count` consecutive priorities.
  std::int32_t take(std::size_t count) {
    if (!next_.has_value()) {
      std::int32_t highest = 0;
      for (const Sheet& sheet : sheets_) {
        for (const cf::ConditionalFormat& format : sheet.conditional_formats()) {
          for (const cf::CFRule& rule : format.rules) {
            highest = std::max(highest, rule.priority);
          }
        }
      }
      next_ = highest + 1;
    }
    const std::int32_t first = *next_;
    *next_ += static_cast<std::int32_t>(count);
    return first;
  }

 private:
  const std::vector<Sheet>& sheets_;
  std::optional<std::int32_t> next_;
};

// The rule lists of format `source` after the edit: its own first, then those re-created from it. The first range
// with a changed formula starts a second list, re-created after the rule's other ranges; a third formula is
// re-created on its own.
void cf_rule_outcomes(std::size_t source, const cf::ConditionalFormat& format, const CfShapes& shapes,
                      const CfLineEdit& e, CfPriorities& priorities, std::vector<CfRuleOutcome>& own_rules,
                      std::vector<CfRuleOutcome>& recreated) {
  const auto recreate = [&](CfShapes s, std::vector<cf::CFCellRange> ranges) {
    CfRuleOutcome r;
    r.source = source;
    r.recreated = true;
    r.priority = priorities.take(format.rules.size());
    r.shapes = std::move(s);
    r.ranges = std::move(ranges);
    recreated.push_back(std::move(r));
  };
  // Ranges keeping the rule's formula, and the second list with the first changed formula.
  CfShapes kept_shapes = shapes;
  std::vector<cf::CFCellRange> kept;
  std::optional<CfShapes> second_shapes;
  std::vector<cf::CFCellRange> second;
  for (const cf::CFCellRange& range : format.sqref) {
    const std::optional<cf::CFCellRange> after = cf_range_after(range, e);
    if (!after.has_value()) {
      continue;
    }
    const CfRangeOutcome outcome = cf_range_outcome(range, shapes, e);
    if (outcome == CfRangeOutcome::kCut) {
      for (std::pair<CfGroup, CfShapes>& piece : cf_cut_pieces(range, shapes, e)) {
        recreate(std::move(piece.second), std::move(piece.first));
      }
      continue;
    }
    const cf::CFCellRange grown = cf_grown_over_insert(*after, e);
    if (outcome == CfRangeOutcome::kKept) {
      kept.push_back(grown);
      continue;
    }
    const CfShapes adjusted = cf_reexpressed(shapes, range.first, after->first, e, false);
    if (!second_shapes.has_value() && !(adjusted == shapes)) {
      second_shapes = adjusted;
      second.push_back(grown);
    } else if (second_shapes.has_value() && adjusted == *second_shapes) {
      cf_take_lost(*second_shapes, adjusted);
      second.push_back(grown);
    } else if (adjusted == shapes) {
      cf_take_lost(kept_shapes, adjusted);
      kept.push_back(grown);
    } else {
      recreate(adjusted, {grown});
    }
  }
  CfRuleOutcome own;
  own.source = source;
  if (!second.empty()) {
    if (kept.empty()) {
      own.shapes = std::move(*second_shapes);
      own.ranges = std::move(second);
    } else {
      recreate(std::move(*second_shapes), std::move(second));
    }
  }
  if (own.ranges.empty()) {
    own.shapes = std::move(kept_shapes);
    own.ranges = std::move(kept);
  }
  own_rules.push_back(std::move(own));
}

// Re-created rule lists equal to an earlier one from the same format join it, ranges appended; two of a format's own
// never meet, and the earlier keeps its place and priority.
void cf_join_equal(std::vector<CfRuleOutcome*>& order) {
  const auto less = [&order](std::uint32_t i, std::uint32_t j) {
    const CfRuleOutcome& a = *order[i];
    const CfRuleOutcome& b = *order[j];
    return a.source != b.source ? a.source < b.source : cf_shapes_compare(a.shapes, b.shapes) < 0;
  };
  std::vector<std::uint32_t> sorted;
  sorted_index_order(sorted, static_cast<std::uint32_t>(order.size()), make_index_less(less));
  // Equal lists sit together in list order; the first of each run, a format's own when it has one, takes the rest.
  std::size_t head = 0;
  for (std::size_t k = 1; k < sorted.size(); ++k) {
    CfRuleOutcome& r = *order[sorted[head]];
    CfRuleOutcome& s = *order[sorted[k]];
    if (s.source != r.source || cf_shapes_compare(s.shapes, r.shapes) != 0) {
      head = k;
      continue;
    }
    assert(s.recreated);
    cf_take_lost(r.shapes, s.shapes);
    r.ranges.insert(r.ranges.end(), s.ranges.begin(), s.ranges.end());
    s.ranges.clear();
  }
}

CfPieceEdit take_cf_piece_edit(std::vector<Sheet>& sheets, std::size_t sheet_index, const StructuralEdit& edit) {
  CfPieceEdit plan;
  if (edit.band.has_value() || edit.count != 1U) {
    return plan;
  }
  const CfLineEdit e = cf_line_edit(edit);
  CfPriorities priorities(sheets);
  std::vector<cf::ConditionalFormat>& formats = sheets[sheet_index].mutable_conditional_formats();
  std::vector<std::optional<CfTakenFormat>> taken;
  std::vector<CfRuleOutcome> own_rules;
  std::vector<CfRuleOutcome> recreated;
  for (std::size_t i = 0; i < formats.size(); ++i) {
    const cf::ConditionalFormat& format = formats[i];
    taken.push_back(cf_taken_format(format, e));
    plan.taken.push_back(taken.back().has_value());
    plan.survives.push_back(!taken.back().has_value() && !format.sqref.empty() && !deleted_whole(format.sqref, edit));
    plan.kept.emplace_back();
    if (taken.back().has_value()) {
      cf_rule_outcomes(i, format, taken.back()->shapes, e, priorities, own_rules, recreated);
    }
  }
  if (own_rules.empty()) {
    return CfPieceEdit{};
  }
  std::vector<CfRuleOutcome*> order;
  for (std::vector<CfRuleOutcome>* list : {&own_rules, &recreated}) {
    for (CfRuleOutcome& r : *list) {
      order.push_back(&r);
    }
  }
  cf_join_equal(order);
  for (CfRuleOutcome* r : order) {
    if (r->recreated || r->ranges != formats[r->source].sqref) {
      cf_merge_neighbours(r->ranges);
    }
  }
  // Each rule list written at its new anchor; a format's own keeps its place, re-created ones follow in order.
  for (const CfRuleOutcome* r : order) {
    if (r->ranges.empty()) {
      continue;
    }
    const cf::ConditionalFormat& source = formats[r->source];
    CfTakenFormat& read = *taken[r->source];
    const CellAddress anchor = cf::sqref_anchor(r->ranges);
    cf::ConditionalFormat out = source;
    out.sqref = r->ranges;
    std::size_t f = 0;
    bool written = true;
    for (std::size_t k = 0; k < out.rules.size() && written; ++k) {
      cf::CFRule& rule = out.rules[k];
      if (r->recreated) {
        rule.priority = r->priority + static_cast<std::int32_t>(k);
      }
      for (std::optional<std::string>* text : {&rule.formula1, &rule.formula2}) {
        if (!text->has_value()) {
          continue;
        }
        const CfShapeWrite writer(r->shapes[f], anchor, e);
        const parser::AstNode* tree = parser::shift_refs(*read.formulas[f].root, *read.arena, writer);
        if (tree == nullptr) {
          written = false;
          break;
        }
        *text = cf_formula_text(read.formulas[f], tree);
        ++f;
      }
    }
    // A rule list whose formula cannot be written at its new anchor is dropped.
    if (!written) {
      continue;
    }
    if (r->recreated) {
      plan.added.push_back(std::move(out));
    } else {
      plan.kept[r->source] = std::move(out);
    }
  }
  take_pieced(formats, plan);
  return plan;
}

// Validations a whole-line edit cuts into pieces: the pieces keeping the
// original form stay the validation, uncut ranges first, and each changed form
// becomes a new validation. A validation with changed pieces
// moves after the untouched ones, its new validations after it.
DvPieceEdit take_dv_piece_edit(Sheet& sheet, const StructuralEdit& edit, const parser::RefTransform& transform) {
  DvPieceEdit plan;
  if (edit.band.has_value() || edit.count != 1U) {
    return plan;
  }
  std::vector<DataValidation>& validations = sheet.mutable_validations();
  const bool row_axis = edit.row_axis;
  for (const DataValidation& dv : validations) {
    Arena arena;
    const std::vector<cf::CFCellRange> ranges = cf_ranges_of(dv.ranges);
    std::optional<CfFormatPieces> found = dv_pieces(dv, ranges, edit, transform, arena);
    plan.taken.push_back(found.has_value());
    plan.survives.push_back(!found.has_value() && !ranges.empty() && !deleted_whole(ranges, edit));
    plan.kept.emplace_back();
    if (!found.has_value() || found->pieces.empty()) {
      continue;
    }
    const PieceGroups groups = group_pieces(*found);
    // The validation over `ranges` whose formulas are `first`'s, written at the new anchor; a copy is a new identity.
    // Nothing when the move pushes a reference off the sheet; a kept group then goes, as a rule's kept block does.
    const auto validation_over = [&](const std::vector<cf::CFCellRange>& piece_ranges,
                                     const CfPiece& first) -> std::optional<DataValidation> {
      std::optional<std::vector<std::string>> texts = piece_formula_texts(*found, piece_ranges, first, row_axis, arena);
      if (!texts.has_value()) {
        return std::nullopt;
      }
      DataValidation out = dv;
      out.ranges = merge_ranges_of(piece_ranges);
      out.formula1 = (*texts)[0];
      if (texts->size() > 1U) {
        out.formula2 = (*texts)[1];
      }
      return out;
    };
    if (!groups.kept.empty()) {
      std::optional<DataValidation> kept =
          validation_over(cf_joined_ranges(uncut_first(groups), row_axis), *groups.kept.front());
      if (kept.has_value()) {
        kept->runtime_id.assign(dv.runtime_id.value());
        if (groups.changed.empty()) {
          plan.kept.back() = std::move(kept);
        } else {
          plan.added.push_back(std::move(*kept));
        }
      }
    }
    for (const auto& group : groups.changed) {
      // Changed pieces of one form become one validation; their ranges are not joined further, as no measured row
      // needs it yet.
      std::vector<cf::CFCellRange> group_ranges;
      for (const CfPiece* piece : group) {
        group_ranges.push_back(cf_piece_range(*piece, row_axis));
      }
      if (std::optional<DataValidation> added = validation_over(group_ranges, *group.front())) {
        plan.added.push_back(std::move(*added));
      }
    }
  }
  if (std::find(plan.taken.begin(), plan.taken.end(), true) == plan.taken.end()) {
    return DvPieceEdit{};
  }
  take_pieced(validations, plan);
  return plan;
}

// Puts the re-adjusted items back after the sheet's own edit: kept ones at
// their document position, new ones after every other item.
template <typename T>
void put_piece_edit(std::vector<T>& items, PieceEdit<T>&& plan) {
  if (plan.taken.empty()) {
    return;
  }
  std::vector<T> out;
  std::size_t next = 0;
  for (std::size_t i = 0; i < plan.taken.size(); ++i) {
    if (plan.taken[i]) {
      if (plan.kept[i].has_value()) {
        out.push_back(std::move(*plan.kept[i]));
      }
    } else if (plan.survives[i] && next < items.size()) {
      out.push_back(std::move(items[next++]));
    }
  }
  assert(next == items.size());
  for (; next < items.size(); ++next) {
    out.push_back(std::move(items[next]));
  }
  for (T& added : plan.added) {
    out.push_back(std::move(added));
  }
  items = std::move(out);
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
      shift_transform(target_sheet_name, edit, /*local_means_target=*/false, &sheet_list);
  const parser::RowColShiftTransform local_transform =
      shift_transform(target_sheet_name, edit, /*local_means_target=*/true, &sheet_list);
  const sheet_names::NameList table_list = sheet_names::table_name_list(wb.tables());
  const std::vector<TableLoss> losses = table_losses(wb.tables(), sheet_index, edit);
  const TableLossTransform name_rewrite(name_transform, losses, &table_list);
  const TableLossTransform local_rewrite(local_transform, losses, &table_list);
  // Chart refs are always sheet-qualified, so the unowned policy is the right one.
  RETURN_IF_ERROR(chart_ref::rewrite_all(wb, name_rewrite));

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
  std::vector<const parser::RefTransform*> per_sheet_transforms(sheets.size(), &name_rewrite);
  per_sheet_transforms[sheet_index] = &local_rewrite;
  bool names_changed = rewrite_defined_names(defined_names, per_sheet_transforms, name_rewrite);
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
    if (eval::table_reshaped(table, sheet_index, edit)) {
      snapshot.reshaped_tables.push_back(eval::name_record_key(table.name));
    }
  }
  snapshot.placeholders = collect_placeholder_tables(wb, sheet_index, edit);

  RowColFormulas formulas =
      collect_row_col_formulas(sheets, wb, target_sheet_name, sheet_index, edit, losses, &table_list);
  std::vector<eval::CellNodeId>& reregister = formulas.reregister;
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
  // Every formula the edit moved or rewrote recomputes, opaque ones included.
  for (const FormulaUpdate& update : formulas.updates) {
    if (!update.dropped) {
      mutator.mark_dirty(update.new_node);
    }
  }
  apply_row_col_texts(formulas.updates, wb);
  rebase_calculated_columns_for_row_delete(wb.mutable_tables(), sheet_index, edit);
  // Metadata formulas follow the same per-sheet policy as cell formulas: a
  // qualified reference to the edited sheet shifts no matter which sheet owns
  // the rule, while an unqualified one is in scope only on the edited sheet.
  // The text is rewritten against pre-edit coordinates, like the cells above
  // and unlike the sqref/anchor rectangles, which `Sheet::insert_rows` and
  // friends move afterwards.
  CfPieceEdit cf_pieces = take_cf_piece_edit(sheets, sheet_index, edit);
  DvPieceEdit dv_pieces = take_dv_piece_edit(sheets[sheet_index], edit, local_rewrite);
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
