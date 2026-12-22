//
// Row and column insert/delete for `Workbook`: the formula rewrite and
// dependency-graph re-keying around `Sheet`'s cell-store shift, plus the
// spill, AutoFilter and defined-name bookkeeping that follows it.

#include <algorithm>
#include <cassert>
#include <cstddef>
#include <cstdint>
#include <iterator>
#include <memory>
#include <mutex>
#include <optional>
#include <string>
#include <string_view>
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

// Conditional formats a whole-line edit re-adjusts per piece, as Excel saves
// them. The edit line cuts each range into pieces; a piece's formula is the
// rule's formula as the piece's first cell sees it after the edit. A rule with
// a changed piece draws one priority per piece, counting up from the book's
// highest, in document order; kept pieces stay in the rule and burn their draw,
// and changed pieces with one formula form one new rule. A reference with an
// absolute column and a relative row cuts per cell under a row edit; under a
// column edit every piece is cut at the edit line only; the per-cell runs are
// found from the reference offsets, not by visiting cells. A format the edit
// cannot touch keeps the whole-line handling, which gives the same text.
// Validations are cut the same way and take no draw.
// Not yet covered, kept as before: a multi-line or band edit, a single-cell rule
// other than one with a range absolute along the edit axis over several lines
// under a delete, a range reaching the sheet's far edge, a block of several
// rules or with x14 data, names, other-sheet, whole-line or structured
// references.
class CfRefScan final : public parser::RefTransform {
 public:
  CfRefScan(bool row_axis, std::uint32_t anchor_along, bool takes_absolute) noexcept
      : row_axis_(row_axis), anchor_along_(anchor_along), takes_absolute_(takes_absolute) {}

  std::optional<parser::Reference> apply(const parser::Reference& ref) const override {
    const bool along_abs = row_axis_ ? ref.row_abs : ref.col_abs;
    if (!ref.sheet.empty() || ref.is_full_col || ref.is_full_row || (along_abs && !takes_absolute_)) {
      covered_ = false;
      return ref;
    }
    if (along_abs) {
      absolute_.push_back(row_axis_ ? ref.row : ref.col);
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
  // A range absolute along the edit at both ends and several lines long is kept as its span; one absolute at a
  // single end keeps the whole-line handling, as no measured row decides how its change counts.
  std::optional<std::pair<parser::Reference, parser::Reference>> apply_range(
      const parser::Reference& lhs, const parser::Reference& rhs) const override {
    const bool lhs_abs = row_axis_ ? lhs.row_abs : lhs.col_abs;
    const bool rhs_abs = row_axis_ ? rhs.row_abs : rhs.col_abs;
    const std::uint32_t lhs_at = row_axis_ ? lhs.row : lhs.col;
    const std::uint32_t rhs_at = row_axis_ ? rhs.row : rhs.col;
    if (lhs_abs != rhs_abs || (lhs_abs && lhs_at != rhs_at && !takes_absolute_)) {
      covered_ = false;
      return std::make_pair(lhs, rhs);
    }
    if (lhs_abs && lhs_at != rhs_at) {
      if (!lhs.sheet.empty() || !rhs.sheet.empty() || lhs.is_full_col || lhs.is_full_row || rhs.is_full_col ||
          rhs.is_full_row) {
        covered_ = false;
      } else {
        spans_.emplace_back(std::min(lhs_at, rhs_at), std::max(lhs_at, rhs_at));
      }
      return std::make_pair(lhs, rhs);
    }
    return parser::RefTransform::apply_range(lhs, rhs);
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
  // The targets along the edit axis of the references absolute along it.
  const std::vector<std::uint32_t>& absolute() const noexcept { return absolute_; }
  // The first and last lines of the ranges absolute along the edit axis at both ends and several lines long.
  const std::vector<std::pair<std::uint32_t, std::uint32_t>>& spans() const noexcept { return spans_; }

 private:
  bool row_axis_;
  std::uint32_t anchor_along_;
  bool takes_absolute_;
  mutable std::vector<std::uint32_t> absolute_;
  mutable std::vector<std::pair<std::uint32_t, std::uint32_t>> spans_;
  mutable bool covered_ = true;
  mutable bool per_cell_ = false;
  mutable std::vector<std::int64_t> offsets_;
};

// Which changes to a reference absolute along the edit axis make a piece differ from the rule's form.
enum class AbsoluteChange : std::uint8_t { kNone, kLost, kAny };

// The edit's transform as a piece's form sees it: a reference absolute along the edit axis keeps its target unless
// the change counts.
class CfFormTransform final : public parser::RefTransform {
 public:
  CfFormTransform(const parser::RefTransform& edit, bool row_axis, AbsoluteChange counts) noexcept
      : edit_(edit), row_axis_(row_axis), counts_(counts) {}

  std::optional<parser::Reference> apply(const parser::Reference& ref) const override {
    if (!along_abs(ref) || counts_ == AbsoluteChange::kAny) {
      return edit_.apply(ref);
    }
    if (counts_ == AbsoluteChange::kLost && !edit_.apply(ref).has_value()) {
      return std::nullopt;
    }
    return ref;
  }
  std::optional<std::pair<parser::Reference, parser::Reference>> apply_range(
      const parser::Reference& lhs, const parser::Reference& rhs) const override {
    if (!along_abs(lhs) || !along_abs(rhs) || counts_ == AbsoluteChange::kAny) {
      return edit_.apply_range(lhs, rhs);
    }
    if (counts_ == AbsoluteChange::kLost && !edit_.apply_range(lhs, rhs).has_value()) {
      return std::nullopt;
    }
    return std::make_pair(lhs, rhs);
  }
  parser::RefCollapse collapse_form() const noexcept override { return edit_.collapse_form(); }

 private:
  bool along_abs(const parser::Reference& ref) const noexcept { return row_axis_ ? ref.row_abs : ref.col_abs; }

  const parser::RefTransform& edit_;
  bool row_axis_;
  AbsoluteChange counts_;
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

// A covered format's formulas, its form at the anchor, and its pieces after the edit in sqref order.
struct CfFormatPieces {
  std::vector<CfFormula> formulas;
  std::string form;
  std::vector<CfPiece> pieces;
};

// Whether `sqref` is one cell.
bool one_cell(const std::vector<cf::CFCellRange>& sqref) {
  return sqref.size() == 1U && sqref.front().first == sqref.front().last;
}

// Whether `edit` may cut `sqref` into pieces: it holds more than one cell, or one when `takes_one_cell`, and stays
// clear of the sheet's far edge along the edit, checked before any formula is parsed.
bool pieces_may_apply(const std::vector<cf::CFCellRange>& sqref, const StructuralEdit& edit, bool takes_one_cell) {
  if (sqref.empty() || (!takes_one_cell && one_cell(sqref))) {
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
                                          const parser::RefTransform& transform, bool takes_absolute, Arena& arena) {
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
  CfRefScan scan(row_axis, along(anchor), takes_absolute);
  for (const CfFormula& f : *formulas) {
    if (parser::shift_refs(*f.root, arena, scan) == nullptr) {
      return std::nullopt;
    }
    roots.push_back(f.root);
  }
  // A span is taken alone and under a delete only, and a single cell only for a span; other mixes keep the
  // whole-line handling.
  const std::vector<std::pair<std::uint32_t, std::uint32_t>>& abs_spans = scan.spans();
  if (!scan.covered() || (abs_spans.empty() && one_cell(sqref)) ||
      (!abs_spans.empty() && (!edit.is_delete || !scan.absolute().empty() || !scan.offsets().empty()))) {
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
  // An insert never counts a change to an absolute target; a delete counts any when it cuts a range, else a lost
  // target when the ranges stay or a reference is relative along the edit. A delete that neither cuts nor moves the
  // ranges counts a span's change only at its first or last line, or under a row edit the line before the last.
  AbsoluteChange counts = AbsoluteChange::kNone;
  bool draws = false;
  if (edit.is_delete && (!scan.absolute().empty() || !abs_spans.empty())) {
    // A delete at a range's last line does not count as cutting it.
    const bool cut = std::any_of(sqref.begin(), sqref.end(), [&](const cf::CFCellRange& range) {
      return along(range.first) <= idx && (idx < along(range.last) || idx == along(range.first));
    });
    const bool moves =
        std::any_of(sqref.begin(), sqref.end(), [&](const cf::CFCellRange& range) { return along(range.first) > idx; });
    if (cut) {
      counts = AbsoluteChange::kAny;
    } else if (!abs_spans.empty()) {
      draws = !moves &&
              std::any_of(abs_spans.begin(), abs_spans.end(), [&](const std::pair<std::uint32_t, std::uint32_t>& s) {
                return idx == s.first || idx == s.second || (row_axis && idx + 1U == s.second);
              });
      counts = draws ? AbsoluteChange::kAny : AbsoluteChange::kNone;
    } else {
      counts = !moves || !offsets.empty() ? AbsoluteChange::kLost : AbsoluteChange::kNone;
      draws = counts == AbsoluteChange::kLost &&
              std::find(scan.absolute().begin(), scan.absolute().end(), idx) != scan.absolute().end();
    }
  }
  if (!draws && std::all_of(sqref.begin(), sqref.end(), [&](const cf::CFCellRange& range) {
        const std::int64_t a1 = along(range.first);
        const std::int64_t a2 = along(range.last);
        return a2 + high < line || (edit.is_delete ? a1 + low > line : a1 + low >= line && a2 + high + 1 < bound);
      })) {
    return std::nullopt;
  }
  const CfFormTransform form_transform(transform, row_axis, counts);
  CfFormatPieces out;
  out.form = cf_trees_form(roots, anchor);
  const auto moved = [&](std::uint32_t old) {
    return edit.is_delete ? old - (old > idx ? 1U : 0U) : old + (old >= idx ? 1U : 0U);
  };
  // The rule's formulas as the old cell `at` sees them after the edit, and their form there.
  const auto seen_from = [&](CellAddress at, CfPiece& piece) {
    std::optional<std::vector<const parser::AstNode*>> copied = cf_trees_moved(roots, anchor, at, arena);
    if (!copied.has_value() || moved(along(at)) >= bound) {
      return false;
    }
    // The form key; it differs from the text's trees only when an absolute-along change does not count.
    std::vector<const parser::AstNode*> form_trees;
    if (!scan.absolute().empty() || !abs_spans.empty()) {
      for (const parser::AstNode* tree : *copied) {
        form_trees.push_back(parser::shift_refs(*tree, arena, form_transform));
        if (form_trees.back() == nullptr) {
          return false;
        }
      }
    }
    for (const parser::AstNode*& tree : *copied) {
      tree = parser::shift_refs(*tree, arena, transform);
      if (tree == nullptr) {
        return false;
      }
    }
    piece.form = cf_trees_form(form_trees.empty() ? *copied : form_trees, cell(moved(along(at)), cross(at)));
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

// The pieces of `format` after `edit`: a single expression or cell-value rule with no extension data.
std::optional<CfFormatPieces> cf_format_pieces(const cf::ConditionalFormat& format, const StructuralEdit& edit,
                                               const parser::RefTransform& transform, Arena& arena) {
  if (format.rules.size() != 1U || format.pivot_scope || format.ext_lst_raw.has_value()) {
    return std::nullopt;
  }
  const cf::CFRule& rule = format.rules.front();
  if ((rule.type != cf::RuleType::Expression && rule.type != cf::RuleType::CellIs) || !rule.id.empty() ||
      rule.ext_lst_raw.has_value() || !rule.formula1.has_value()) {
    return std::nullopt;
  }
  // A single cell is taken only for a span under a delete, and a span needs a formula holding both ':' and '$'.
  const auto may_hold_span = [](const std::optional<std::string>& f) {
    return f.has_value() && f->find(':') != std::string::npos && f->find('$') != std::string::npos;
  };
  const bool takes_one_cell = edit.is_delete && (may_hold_span(rule.formula1) || may_hold_span(rule.formula2));
  if (!pieces_may_apply(format.sqref, edit, takes_one_cell)) {
    return std::nullopt;
  }
  return edit_pieces(format.sqref, cf_rule_formulas(rule, arena), edit, transform, true, arena);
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

// The pieces of validation `dv` over `ranges` after `edit`, cut as a rule's are.
std::optional<CfFormatPieces> dv_pieces(const DataValidation& dv, const std::vector<cf::CFCellRange>& ranges,
                                        const StructuralEdit& edit, const parser::RefTransform& transform,
                                        Arena& arena) {
  if (dv.formula1.empty() || !pieces_may_apply(ranges, edit, false)) {
    return std::nullopt;
  }
  return edit_pieces(ranges, dv_formulas(dv, arena), edit, transform, false, arena);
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

// The pieces that keep the original form, and the changed ones grouped by form in document order, each group with
// the draw of its first piece: `draw` plus the piece's position.
struct PieceGroups {
  std::vector<const CfPiece*> kept;
  std::vector<std::pair<std::int32_t, std::vector<const CfPiece*>>> changed;
};

PieceGroups group_pieces(const CfFormatPieces& found, std::int32_t draw) {
  PieceGroups out;
  const bool changed =
      std::any_of(found.pieces.begin(), found.pieces.end(), [&](const CfPiece& p) { return p.form != found.form; });
  for (const CfPiece& piece : found.pieces) {
    ++draw;
    if (!changed || piece.form == found.form) {
      out.kept.push_back(&piece);
      continue;
    }
    auto group = std::find_if(out.changed.begin(), out.changed.end(),
                              [&](const auto& g) { return g.second.front()->form == piece.form; });
    if (group == out.changed.end()) {
      out.changed.emplace_back(draw, std::vector<const CfPiece*>{&piece});
    } else {
      group->second.push_back(&piece);
    }
  }
  return out;
}

// A split rule's kept pieces with the ranges the edit did not cut first, in their place, then the kept pieces of cut
// ranges.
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

// The edited sheet's conditional formats or validations this path re-adjusts,
// taken out of the sheet before the edit and put back after it.
template <typename T>
struct PieceEdit {
  std::vector<bool> taken;     // per item, document order
  std::vector<bool> survives;  // per item left to the sheet's own edit
  std::vector<std::optional<T>> kept;
  std::vector<T> added;  // draw order
};
using CfPieceEdit = PieceEdit<cf::ConditionalFormat>;
using DvPieceEdit = PieceEdit<DataValidation>;

// Whether `edit`, a one-line delete, removes every range of `ranges`.
bool deleted_whole(const std::vector<cf::CFCellRange>& ranges, const StructuralEdit& edit) {
  const bool row_axis = edit.row_axis;
  return edit.is_delete && std::all_of(ranges.begin(), ranges.end(), [&](const cf::CFCellRange& r) {
           return (row_axis ? r.first.row : r.first.col) == edit.index &&
                  (row_axis ? r.last.row : r.last.col) == edit.index;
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

CfPieceEdit take_cf_piece_edit(std::vector<Sheet>& sheets, std::size_t sheet_index, const StructuralEdit& edit,
                               const parser::RefTransform& transform) {
  CfPieceEdit plan;
  if (edit.band.has_value() || edit.count != 1U) {
    return plan;
  }
  // The book's highest priority, read when the first draw is made.
  std::optional<std::int32_t> next;
  const auto book_highest = [&sheets] {
    std::int32_t highest = 0;
    for (const Sheet& sheet : sheets) {
      for (const cf::ConditionalFormat& format : sheet.conditional_formats()) {
        for (const cf::CFRule& rule : format.rules) {
          highest = std::max(highest, rule.priority);
        }
      }
    }
    return highest;
  };
  std::vector<cf::ConditionalFormat>& formats = sheets[sheet_index].mutable_conditional_formats();
  const bool row_axis = edit.row_axis;
  for (cf::ConditionalFormat& format : formats) {
    Arena arena;
    std::optional<CfFormatPieces> found = cf_format_pieces(format, edit, transform, arena);
    plan.taken.push_back(found.has_value());
    plan.survives.push_back(!found.has_value() && !format.sqref.empty() && !deleted_whole(format.sqref, edit));
    plan.kept.emplace_back();
    if (!found.has_value() || found->pieces.empty()) {
      continue;
    }
    const bool changed = std::any_of(found->pieces.begin(), found->pieces.end(),
                                     [&](const CfPiece& p) { return p.form != found->form; });
    std::int32_t draw = 0;
    if (changed) {
      if (!next.has_value()) {
        next = book_highest();
      }
      draw = *next;
      *next += static_cast<std::int32_t>(found->pieces.size());
    }
    const PieceGroups groups = group_pieces(*found, draw);
    // A rule over `ranges` whose formulas are `first`'s, written at the new anchor.
    const auto rule_over = [&](const std::vector<cf::CFCellRange>& ranges, const CfPiece& first,
                               std::int32_t priority) -> std::optional<cf::ConditionalFormat> {
      std::optional<std::vector<std::string>> texts = piece_formula_texts(*found, ranges, first, row_axis, arena);
      if (!texts.has_value()) {
        return std::nullopt;
      }
      cf::ConditionalFormat out;
      out.sqref = ranges;
      out.rules.push_back(format.rules.front());
      cf::CFRule& rule = out.rules.front();
      rule.priority = priority;
      rule.formula1 = (*texts)[0];
      if (rule.formula2.has_value() && texts->size() > 1U) {
        rule.formula2 = (*texts)[1];
      }
      return out;
    };
    if (!groups.kept.empty()) {
      plan.kept.back() = rule_over(cf_joined_ranges(uncut_first(groups), row_axis), *groups.kept.front(),
                                   format.rules.front().priority);
    }
    for (const auto& [priority, members] : groups.changed) {
      if (std::optional<cf::ConditionalFormat> added =
              rule_over(cf_joined_ranges(members, row_axis), *members.front(), priority)) {
        plan.added.push_back(std::move(*added));
      }
    }
  }
  if (std::find(plan.taken.begin(), plan.taken.end(), true) == plan.taken.end()) {
    return CfPieceEdit{};
  }
  take_pieced(formats, plan);
  return plan;
}

// Validations a whole-line edit cuts as it cuts a rule, without a draw: the
// pieces keeping the original form stay the validation, uncut ranges first, and
// each changed form becomes a new validation. A validation with changed pieces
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
    const PieceGroups groups = group_pieces(*found, 0);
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
      for (const CfPiece* piece : group.second) {
        group_ranges.push_back(cf_piece_range(*piece, row_axis));
      }
      if (std::optional<DataValidation> added = validation_over(group_ranges, *group.second.front())) {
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
  CfPieceEdit cf_pieces = take_cf_piece_edit(sheets, sheet_index, edit, local_rewrite);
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
