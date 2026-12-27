#include <algorithm>
#include <array>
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
#include "cell.h"
#include "chart/chart_ref.h"
#include "chart/chart_template.h"
#include "data_table.h"
#include "defined_name.h"
#include "defined_name_table.h"
#include "eval/dep_graph.h"
#include "eval/recalc_engine.h"
#include "eval/text_format/display_text.h"
#include "excel_locale.h"
#include "io/auto_filter_xml.h"
#include "io/xlsb/table_records.h"
#include "io/xml_escape.h"
#include "merge_range.h"
#include "new_workbook_defaults.h"
#include "parser/ast.h"
#include "parser/ast_format.h"
#include "parser/ast_shift.h"
#include "parser/ref_transforms.h"
#include "parser/reference.h"
#include "parser/structured_ref_payload.h"
#include "parser/structured_ref_spelling.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_table.h"
#include "sheet.h"
#include "sheet_index_error.h"
#include "sheet_metadata.h"
#include "sheet_name.h"
#include "styles.h"
#include "table.h"
#include "table_calc_column.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/name_syntax.h"
#include "utils/status_macros.h"
#include "utils/strings.h"
#include "utils/text_ops.h"
#include "value.h"
#include "workbook.h"
#include "workbook_formula_index.h"
#include "workbook_internal.h"
#include "workbook_ref_rewrite.h"
#include "workbook_table_loss.h"

namespace formulon {

namespace {

/// True when writing `name` or `display_name` collides with either of `existing`'s names.
template <typename Existing>
bool names_collide(const Existing& existing, std::string_view name, std::string_view display_name) {
  return detail::table_named(existing, name) || detail::table_named(existing, display_name);
}

bool name_in_use(const std::vector<TableMetadata>& tables, const std::vector<io::xlsb::XlsbRetainedTable>& retained,
                 const DefinedNameTable& defined_names, std::string_view name, std::string_view display_name,
                 std::optional<std::size_t> self) {
  for (std::size_t i = 0; i < tables.size(); ++i) {
    if (i != self && names_collide(tables[i], name, display_name)) {
      return true;
    }
  }
  for (const io::xlsb::XlsbRetainedTable& existing : retained) {
    if (names_collide(existing, name, display_name)) {
      return true;
    }
  }
  // A defined name of any scope owns its name against tables.
  const DefinedNameIndex& index = defined_names.index();
  return index.collides(name, NameScope::any()) || index.collides(display_name, NameScope::any());
}

Expected<void, Error> check_table_name_syntax(const Workbook& wb, std::string_view name, std::string_view display_name,
                                              std::optional<std::size_t> self) {
  // The display name's syntax already refuses a control; one in the name also makes Excel fail to open the file.
  bool invalid = name.empty() || strings::has_ascii_control(name) || !is_valid_table_name(display_name);
  if (!invalid) {
    const LocaleFacts& locale = locale_facts(wb.excel_profile());
    const bool keeps_own_name = self.has_value() && detail::table_named(wb.tables()[*self], name);
    invalid = !keeps_own_name && (opens_with_r1c1(name, locale.r1c1_row, locale.r1c1_col) ||
                                  opens_with_r1c1(display_name, locale.r1c1_row, locale.r1c1_col));
  }
  if (invalid) {
    return detail::invalid_argument(
        "name is not a valid table name",
        "name=\"" + std::string(name) + "\" display_name=\"" + std::string(display_name) + "\"");
  }
  return Expected<void, Error>::Ok();
}

Expected<void, Error> check_table_name_available(const Workbook& wb, std::string_view name,
                                                 std::string_view display_name, std::optional<std::size_t> self) {
  if (name_in_use(wb.tables(), io::xlsb::xlsb_retained_tables(wb), wb.defined_name_table(), name, display_name, self)) {
    return make_error(FormulonErrorCode::kAlreadyExists, "table name already exists",
                      "name=\"" + std::string(name) + "\"");
  }
  return Expected<void, Error>::Ok();
}

}  // namespace

Expected<void, Error> Workbook::check_add_table(std::size_t sheet_index, std::string_view ref,
                                                const std::optional<MergeRange>& rect, std::string_view name,
                                                std::string_view display_name, std::size_t column_count,
                                                bool header_row, bool totals_row,
                                                std::optional<std::string_view> style_name) const {
  if (sheet_index >= sheet_count()) {
    return sheet_index_out_of_range(sheet_index, sheet_count());
  }
  if (ref.empty() || name.empty() || display_name.empty() || column_count == 0U) {
    return detail::invalid_argument("name, range, or column_names is empty");
  }
  const std::size_t width = rect ? static_cast<std::size_t>(rect->last_col - rect->first_col) + 1U : 0U;
  if (width != column_count) {
    return detail::invalid_argument("column_count does not match the range width",
                                    "ref=" + std::string(ref) + " column_count=" + std::to_string(column_count));
  }
  const bool header_only = header_row && rect->first_row == rect->last_row;
  if (header_only && totals_row) {
    return detail::invalid_argument("header_row and totals_row need a range of at least two rows",
                                    "ref=" + std::string(ref));
  }
  RETURN_IF_ERROR(check_table_name_syntax(*this, name, display_name, std::nullopt));
  RETURN_IF_ERROR(check_table_name_available(*this, name, display_name, std::nullopt));
  if (style_name.has_value()) {
    RETURN_IF_ERROR(check_style_kind(*style_name, StyleKind::kTable));
  }
  if (header_only && rect->last_row + 1U >= Sheet::kMaxRows) {
    return make_error(FormulonErrorCode::kPreconditionFailed,
                      "range cannot be a header row on the last row of the grid", "ref=" + std::string(ref));
  }
  return Expected<void, Error>::Ok();
}

namespace detail {

std::optional<CellAddress> cell_before_shifts(std::size_t sheet_index, std::uint32_t row, std::uint32_t col,
                                              const std::vector<PendingShift>& pending) {
  CellAddress at{row, col};
  for (auto it = pending.rbegin(); it != pending.rend(); ++it) {
    const Expected<StructuralEdit, Error> edit = detail::band_edit_of(it->range, it->shift);
    if (it->sheet_index != sheet_index || !edit.has_value()) {
      continue;
    }
    const StructuralEdit& e = edit.value();
    std::uint32_t& coord = e.row_axis ? at.row : at.col;
    const std::uint32_t across = e.row_axis ? at.col : at.row;
    if (e.band.has_value() && (across < e.band->first || across > e.band->last)) {
      continue;
    }
    if (!e.is_delete) {
      if (coord >= e.index && coord - e.index < e.count) {
        return std::nullopt;
      }
      coord = coord >= e.index ? coord - e.count : coord;
    } else if (coord >= e.index) {
      if (static_cast<std::uint64_t>(coord) + e.count >= a1::axis_extent(e.row_axis)) {
        return std::nullopt;
      }
      coord += e.count;
    }
  }
  return at;
}

Expected<void, Error> check_table_range_free(const Workbook& wb, std::size_t sheet_index, const MergeRange& rect,
                                             std::optional<std::size_t> self, bool unmerge_inside,
                                             const std::vector<PendingShift>& pending) {
  const auto refuse = [&](const char* what) {
    std::string ref;
    append_a1_rectangle(ref, rect);
    return make_error(FormulonErrorCode::kPreconditionFailed, what, "ref=" + ref);
  };
  // Whether a structure now at `at` lies over `rect` once the pending shifts have moved it.
  const auto meets = [&](const MergeRange& at) {
    const std::optional<MergeRange> moved = rect_after_shifts(at, sheet_index, pending, /*straddle_drops=*/false);
    return moved.has_value() && intersects(rect, *moved);
  };
  for (std::size_t i = 0; i < wb.tables().size(); ++i) {
    const std::optional<MergeRange> other_rect = table_rect_on_sheet(wb.tables()[i], sheet_index);
    if (i != self && other_rect && meets(*other_rect)) {
      return refuse("table range overlaps another table");
    }
  }
  for (const io::xlsb::XlsbRetainedTable& kept : io::xlsb::xlsb_retained_tables(wb)) {
    const std::optional<MergeRange> kept_rect = parse_a1_rectangle(kept.ref);
    if (kept.sheet_index == sheet_index && kept_rect && meets(*kept_rect)) {
      return refuse("table range overlaps another table");
    }
  }
  const Sheet& sheet = wb.sheet(sheet_index);
  for (const std::unique_ptr<pivot::PivotTable>& pivot : sheet.pivot_tables()) {
    if (pivot != nullptr && meets(pivot_occupied_extent(*pivot))) {
      return refuse("table range overlaps a PivotTable");
    }
  }
  for (const DataTable& data_table : sheet.data_tables()) {
    if (meets(normalized(data_table.ref))) {
      return refuse("table range overlaps a data table");
    }
  }
  // A shift can bring a block from below the range into it.
  const std::vector<MergeRange> blocks =
      pending.empty() ? sheet.array_blocks_in(rect.last_row, rect.last_col) : sheet.array_blocks();
  for (const MergeRange& block : blocks) {
    if (block.last_row == block.first_row && block.last_col == block.first_col) {
      continue;
    }
    if (meets(block)) {
      return refuse("range must not hold a multi-cell array formula");
    }
  }
  for (const MergeRange& merge : sheet.merges()) {
    // A shift unmerges a merge straddling its band.
    const std::optional<MergeRange> m =
        rect_after_shifts(normalized(merge), sheet_index, pending, /*straddle_drops=*/true);
    if (m && intersects(*m, rect) && !(unmerge_inside && contains(rect, *m))) {
      return refuse(unmerge_inside ? "table range cuts through merged cells" : "table range overlaps merged cells");
    }
  }
  return Expected<void, Error>::Ok();
}

}  // namespace detail

Expected<std::size_t, Error> Workbook::add_table(TableMetadata table) {
  const auto rect = parse_a1_rectangle(table.ref);
  RETURN_IF_ERROR(check_add_table(
      table.sheet_index, table.ref, rect, table.name, table.display_name, table.columns.size(), table.header_row,
      table.totals_row,
      table.style_info.present ? std::optional<std::string_view>(table.style_info.name) : std::nullopt));
  // A header-only range takes a blank data row below it.
  const bool header_only = table.header_row && rect->first_row == rect->last_row;
  MergeRange extent = *rect;
  std::vector<PendingShift> shifts;
  if (header_only) {
    const MergeRange placeholder{rect->last_row + 1U, rect->first_col, rect->last_row + 1U, rect->last_col};
    for (std::uint32_t col = placeholder.first_col; col <= placeholder.last_col && shifts.empty(); ++col) {
      if (detail::cell_is_occupied(sheets_[table.sheet_index], placeholder.first_row, col)) {
        RETURN_IF_ERROR(check_band_edit(table.sheet_index, placeholder, CellShift::kDown));
        shifts.push_back(PendingShift{table.sheet_index, placeholder, CellShift::kDown});
      }
    }
    extent.last_row = placeholder.last_row;
  }
  RETURN_IF_ERROR(
      detail::check_table_range_free(*this, table.sheet_index, extent, std::nullopt, /*unmerge_inside=*/true, shifts));
  // An occupied row under a header-only range moves down within the table's columns.
  if (!shifts.empty()) {
    const Expected<void, Error> shifted = insert_cells(table.sheet_index, shifts.front().range, CellShift::kDown);
    assert(shifted.has_value());
    RETURN_IF_ERROR(shifted);
  }
  if (header_only) {
    detail::set_table_ref(table, extent);
    table.insert_row = true;
    table.insert_row_shift = !shifts.empty();
  }
  table.id = next_free_table_id(0);
  std::vector<std::string> names;
  names.reserve(table.columns.size());
  for (const TableColumn& column : table.columns) {
    names.push_back(column.name);
  }
  detail::name_new_table_columns(names, new_workbook_defaults(excel_profile_.locale).column_word);
  std::vector<std::uint32_t> renamed_columns;
  for (std::size_t i = 0; i < names.size(); ++i) {
    TableColumn& column = table.columns[i];
    if (column.name != names[i]) {
      renamed_columns.push_back(static_cast<std::uint32_t>(i));
      column.name = std::move(names[i]);
    }
    column.id = static_cast<std::uint32_t>(i) + 1U;
  }
  // Excel unmerges the merges a new table covers.
  RETURN_IF_ERROR(remove_merges_intersecting(table.sheet_index, extent));
  detail::reset_table_auto_filter(table);
  // A column already holding one formula becomes a calculated column; its cells stay as they are.
  for (std::size_t i = 0; i < table.columns.size(); ++i) {
    TableColumn& column = table.columns[i];
    if (!column.calculated_column_formula.empty()) {
      continue;
    }
    if (std::optional<std::string> inferred = infer_calculated_column(sheets_[table.sheet_index], table, i)) {
      detail::set_calculated_column_formula(column, std::move(*inferred));
    }
  }
  // A new table has never shown a totals row; one created with it is shown from the start.
  table.totals_row_shown = false;
  tables_.push_back(std::move(table));
  const std::size_t index = tables_.size() - 1U;
  const TableMetadata& created = tables_.back();
  if (created.header_row) {
    for (const std::uint32_t i : renamed_columns) {
      put_cell_text(created.sheet_index, rect->first_row, rect->first_col + i, created.columns[i].name);
    }
  }
  if (created.totals_row) {
    tables_[index].totals_row_shown.reset();
    bool blank = true;
    for (std::uint32_t col = rect->first_col; col <= rect->last_col && blank; ++col) {
      blank = !detail::cell_is_occupied(sheets_[created.sheet_index], extent.last_row, col);
    }
    bool configured = false;
    for (const TableColumn& col : created.columns) {
      configured =
          configured || !col.totals_function.empty() || !col.totals_label.empty() || !col.totals_row_formula.empty();
    }
    // Content in the totals row wins, each column read from its own cell; columns given settings keep them; only a
    // blank row over bare columns takes the defaults.
    if (!blank) {
      for (std::size_t column = 0; column < created.columns.size(); ++column) {
        sync_table_totals_cell(index, column);
      }
    } else if (!configured) {
      apply_totals_defaults(index);
      for (std::size_t column = 0; column < created.columns.size(); ++column) {
        const TableColumn& col = created.columns[column];
        if (!col.totals_function.empty() || !col.totals_label.empty()) {
          RETURN_IF_ERROR(write_table_totals_cell(index, column));
        }
      }
    }
  }
  // A structured reference can already exist in a formula authored ahead of
  // its table, so both names need the scoped reindex a defined-name edit gets.
  reindex_formulas_for_table_change({created.name, created.display_name});
  return index;
}

namespace {

// `Workbook::check_table_resize` for table `index` whose range is `current`
// (none when unparsable) and which shows a header row when `header_row`.
Expected<void, Error> check_resize(const Workbook& wb, std::size_t index, const MergeRange& rect,
                                   const MergeRange* current, bool header_row,
                                   const std::vector<PendingShift>& pending) {
  const TableMetadata& table = wb.tables()[index];
  if (current != nullptr && *current == rect) {
    return Expected<void, Error>::Ok();
  }
  if (current != nullptr && current->first_row != rect.first_row) {
    return detail::invalid_argument("table range must keep its first row", "ref=" + table.ref);
  }
  if (current != nullptr && (rect.last_row < current->first_row || rect.first_col > current->last_col ||
                             rect.last_col < current->first_col)) {
    return detail::invalid_argument("table range must overlap the table", "ref=" + table.ref);
  }
  if (current != nullptr && rect.first_col < current->first_col) {
    return detail::invalid_argument("table range cannot add columns on the left", "ref=" + table.ref);
  }
  // Excel takes a spill into an added column as a one-cell array; the engine keeps the spill out instead.
  if (current != nullptr && rect.last_col > current->last_col) {
    const Sheet& sheet = wb.sheet(table.sheet_index);
    for (std::uint32_t row = rect.first_row; row <= rect.last_row; ++row) {
      for (std::uint32_t col = current->last_col + 1U; col <= rect.last_col; ++col) {
        if (sheet.committed_spill_footprint_covering(row, col).has_value()) {
          return make_error(FormulonErrorCode::kPreconditionFailed, "table range would cover a spill",
                            "ref=" + table.ref);
        }
      }
    }
  }
  if (header_row && rect.first_row == rect.last_row) {
    return detail::invalid_argument("table range has no data row", "ref=" + table.ref);
  }
  // Excel answers such a resize with a silent no-op; the engine refuses it instead.
  if (table.insert_row_shift) {
    return make_error(FormulonErrorCode::kPreconditionFailed,
                      "table range cannot change while the cells its creation shifted down are marked",
                      "ref=" + table.ref);
  }
  return detail::check_table_range_free(wb, table.sheet_index, rect, index, /*unmerge_inside=*/false, pending);
}

}  // namespace

Expected<void, Error> Workbook::check_table_resize(std::size_t index, const MergeRange& rect) const {
  RETURN_IF_ERROR(detail::check_table_index(index, tables_.size()));
  const std::optional<MergeRange> current = parse_a1_rectangle(tables_[index].ref);
  return check_resize(*this, index, rect, current ? &*current : nullptr, tables_[index].header_row, {});
}

Expected<void, Error> Workbook::check_table_resize(std::size_t index, const MergeRange& rect, const TableShape& assumed,
                                                   const std::vector<PendingShift>& pending) const {
  RETURN_IF_ERROR(detail::check_table_index(index, tables_.size()));
  return check_resize(*this, index, rect, &assumed.rect, assumed.header_row, pending);
}

Expected<void, Error> Workbook::resize_table(std::size_t index, const MergeRange& rect) {
  RETURN_IF_ERROR(check_table_resize(index, rect));
  const std::optional<MergeRange> current = parse_a1_rectangle(tables_[index].ref);
  if (current && *current == rect) {
    return Expected<void, Error>::Ok();
  }
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  const eval::RecalcEngine::LockedMutator mutator = engine_->locked_mutator();
  if (current) {
    const std::size_t dropped_left = rect.first_col - current->first_col;
    const std::size_t dropped_right = current->last_col > rect.last_col ? current->last_col - rect.last_col : 0U;
    if (dropped_left + dropped_right > 0U) {
      RETURN_IF_ERROR(drop_table_columns_locked(index, dropped_left, dropped_right));
    }
  }
  detail::set_table_ref(tables_[index], rect);
  if (current && rect.last_col > current->last_col) {
    add_resized_table_columns_locked(index, current->last_col + 1U, rect);
  }
  detail::finish_table_extent_change_locked(*this, sheets_, mutator, defined_names_, index);
  bump_reference_epoch();
  return Expected<void, Error>::Ok();
}

Expected<void, Error> Workbook::drop_table_columns_locked(std::size_t index, std::size_t left, std::size_t right) {
  const eval::RecalcEngine::LockedMutator mutator = engine_->locked_mutator();
  TableMetadata& table = tables_[index];
  TableLoss loss{table.name, table.display_name, false, {}, {}};
  for (std::size_t i = 0; i < table.columns.size(); ++i) {
    loss.all_columns.push_back(table.columns[i].name);
    if (i < left || i + right >= table.columns.size()) {
      loss.columns.push_back(table.columns[i].name);
    }
  }
  // Excel rewrites a structured reference to a dropped column to #REF!; the dropped cells stay as plain cells.
  const std::vector<TableLoss> losses{std::move(loss)};
  const sheet_names::NameList table_list = sheet_names::table_name_list(tables_);
  const parser::IdentityTransform identity;
  const TableLossTransform transform(identity, losses, &table_list);
  const bool defined_names_changed = rewrite_workbook_references(*this, sheets_, defined_names_, tables_, pivot_caches_,
                                                                 transform, mutator, kept_tree_bytes_, {}, {}, {});
  RETURN_IF_ERROR(chart_ref::rewrite_all(*this, transform));
  std::vector<TableColumn>& columns = tables_[index].columns;
  columns.erase(columns.end() - static_cast<std::ptrdiff_t>(right), columns.end());
  columns.erase(columns.begin(), columns.begin() + static_cast<std::ptrdiff_t>(left));
  if (defined_names_changed) {
    mark_all_formulas_dirty_locked(sheets_, mutator);
  }
  return Expected<void, Error>::Ok();
}

void Workbook::add_resized_table_columns_locked(std::size_t index, std::uint32_t first_col, const MergeRange& rect) {
  const eval::RecalcEngine::LockedMutator mutator = engine_->locked_mutator();
  TableMetadata& table = tables_[index];
  const Sheet& sheet = sheets_[table.sheet_index];
  // An added column is named by its header cell's displayed text, else as a new table's blank header is.
  std::vector<std::string> names;
  for (const TableColumn& column : table.columns) {
    names.push_back(column.name);
  }
  const std::size_t kept = names.size();
  for (std::uint32_t col = first_col; col <= rect.last_col; ++col) {
    names.push_back(table.header_row ? text_format::format_cell_for_display(*this, sheet, rect.first_row, col).text
                                     : std::string());
  }
  detail::name_new_table_columns(names, new_workbook_defaults(excel_profile_.locale).column_word);
  std::uint32_t next_id = detail::next_table_column_id(table);
  for (std::size_t i = kept; i < names.size(); ++i) {
    TableColumn column;
    column.id = next_id++;
    column.name = names[i];
    table.columns.push_back(std::move(column));
    if (table.header_row) {
      const std::uint32_t col = first_col + static_cast<std::uint32_t>(i - kept);
      put_cell_text_locked(table.sheet_index, rect.first_row, col, names[i]);
      detail::mark_dependents_dirty(mutator, make_node(table.sheet_index, rect.first_row, col));
    }
  }
}

namespace {

// Whether no cell `grown` newly covers beyond `extent`, outside the written `rect`, holds a value, a formula or a
// spill.
bool table_growth_band_free(const Sheet& sheet, const MergeRange& extent, const MergeRange& grown,
                            const MergeRange& rect) {
  for (std::uint32_t row = grown.first_row; row <= grown.last_row; ++row) {
    for (std::uint32_t col = grown.first_col; col <= grown.last_col; ++col) {
      if (!contains(extent, row, col) && !contains(rect, row, col) && detail::cell_is_occupied(sheet, row, col)) {
        return false;
      }
    }
  }
  return true;
}

}  // namespace

std::optional<TableGrowth> Workbook::plan_table_growth(std::size_t sheet_index, const MergeRange& rect) const {
  if (sheet_index >= sheets_.size() || sheets_[sheet_index].protection().locks_sheet()) {
    return std::nullopt;
  }
  const Sheet& sheet = sheets_[sheet_index];
  bool met = false;
  std::optional<TableGrowth> found;
  for (std::size_t i = 0; i < tables_.size(); ++i) {
    const TableMetadata& table = tables_[i];
    const std::optional<MergeRange> extent = parse_a1_rectangle(table.ref);
    if (table.sheet_index != sheet_index || !extent) {
      continue;
    }
    const bool has_right = extent->last_col + 1U < Sheet::kMaxCols;
    const bool has_below = extent->last_row + 1U < Sheet::kMaxRows;
    const MergeRange right{extent->first_row, extent->last_col + 1U, extent->last_row, extent->last_col + 1U};
    const MergeRange below{extent->last_row + 1U, extent->first_col, extent->last_row + 1U, extent->last_col};
    const bool grows_right = has_right && intersects(rect, right);
    const bool grows_down = has_below && intersects(rect, below);
    if (!grows_right && !grows_down) {
      continue;
    }
    // An entry meeting two tables grows neither.
    if (met) {
      return std::nullopt;
    }
    met = true;
    // The table grows to the entry's far edge; a totals row stays its last row.
    MergeRange grown = *extent;
    grown.last_col = grows_right ? std::max(extent->last_col + 1U, rect.last_col) : extent->last_col;
    grown.last_row = grows_down ? std::max(extent->last_row + 1U, rect.last_row) : extent->last_row;
    if (!table.header_row || (table.totals_row && grows_down) || !contains(grown, rect) ||
        !table_growth_band_free(sheet, *extent, grown, rect) || !check_table_resize(i, grown)) {
      continue;
    }
    found = TableGrowth{i, grown};
  }
  return found;
}

void Workbook::grow_table(const TableGrowth& growth) {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  TableMetadata& table = tables_[growth.table];
  const MergeRange before = parse_a1_rectangle(table.ref).value();
  Sheet& sheet = sheets_[table.sheet_index];
  detail::set_table_ref(table, growth.grown);
  const eval::RecalcEngine::LockedMutator mutator = engine_->locked_mutator();
  if (growth.grown.last_col > before.last_col) {
    detail::add_table_columns_locked(table, table.columns.size(), growth.grown.last_col - before.last_col, growth.grown,
                                     sheet, table.sheet_index, mutator,
                                     new_workbook_defaults(excel_profile_.locale).column_word);
  }
  if (growth.grown.last_row > before.last_row) {
    detail::fill_calculated_columns_locked(*this, sheet, mutator, table, before.last_row + 1U, growth.grown.last_row,
                                           0U, table.columns.size() - 1U);
  }
  detail::finish_table_extent_change_locked(*this, sheets_, mutator, defined_names_, growth.table);
  bump_reference_epoch();
}

namespace {

// The parsed calculated-column formula of `column` in `arena`, or nullptr when it does not parse.
const parser::AstNode* parse_calculated_column(const TableColumn& column, Workbook::PrefixFilter strips_prefix,
                                               Arena& arena) {
  const std::string text = Workbook::normalize_formula_text("=" + column.calculated_column_formula,
                                                            Workbook::FormulaSource::kRendered, strips_prefix);
  return parse_stored_formula(text, arena);
}

}  // namespace

void Workbook::set_tables(std::vector<TableMetadata> tables) {
  std::vector<std::string> names;
  for (const std::vector<TableMetadata>* list : {&tables_, &tables}) {
    for (const TableMetadata& table : *list) {
      names.push_back(table.name);
      names.push_back(table.display_name);
    }
  }
  // Excel opens a lone surrogate in a column name as U+0020; the header cell keeps it.
  for (TableMetadata& table : tables) {
    for (TableColumn& column : table.columns) {
      replace_lone_surrogates_with_space(column.name);
    }
  }
  tables_ = std::move(tables);
  reindex_formulas_for_table_change(names);
}

std::uint32_t Workbook::next_free_table_id(std::uint32_t after) const {
  for (const TableMetadata& existing : tables_) {
    after = after > existing.id ? after : existing.id;
  }
  const std::vector<io::xlsb::XlsbRetainedTable> retained = io::xlsb::xlsb_retained_tables(*this);
  std::uint32_t next_id = after + 1U;
  // A table part kept verbatim still owns its id.
  for (bool taken = true; taken;) {
    taken = false;
    for (const io::xlsb::XlsbRetainedTable& kept : retained) {
      if (kept.id == next_id) {
        ++next_id;
        taken = true;
      }
    }
  }
  return next_id;
}

std::string Workbook::next_default_table_name(std::string_view word) const {
  const std::vector<io::xlsb::XlsbRetainedTable> retained = io::xlsb::xlsb_retained_tables(*this);
  for (std::size_t n = 1;; ++n) {
    const std::string candidate = std::string(word) + std::to_string(n);
    if (!name_in_use(tables_, retained, defined_names_, candidate, candidate, std::nullopt)) {
      return candidate;
    }
  }
}

std::optional<std::size_t> Workbook::table_containing(std::size_t sheet_index, std::uint32_t row,
                                                      std::uint32_t col) const noexcept {
  for (std::size_t i = 0; i < tables_.size(); ++i) {
    if (tables_[i].sheet_index != sheet_index) {
      continue;
    }
    const std::optional<MergeRange> rect = parse_a1_rectangle(tables_[i].ref);
    if (rect && contains(*rect, row, col)) {
      return i;
    }
  }
  return std::nullopt;
}

bool Workbook::is_table_name(std::string_view name) const noexcept {
  return sheet_names::resolve_table(tables_, name) != sheet_names::kNotFound;
}

void Workbook::reindex_formulas_for_table_change(const std::vector<std::string>& table_names) {
  if (table_names.empty()) {
    return;
  }
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  const eval::RecalcEngine::LockedMutator mutator = engine_->locked_mutator();
  reindex_formulas_referencing_table(sheets_, mutator, *this, table_names);
  sync_table_spill_barriers_locked(sheets_, mutator, tables_);
}

namespace {

/// Maps a structured reference's table name that resolves to `tables[index]`
/// (still under its old names) to the table's new display name.
class TableRenameTransform final : public parser::RefTransform {
 public:
  TableRenameTransform(const std::vector<TableMetadata>& tables, std::size_t index, std::string_view new_name)
      : tables_(tables), index_(index), new_name_(new_name) {}

  std::optional<parser::Reference> apply(const parser::Reference& ref) const override { return ref; }

  std::optional<parser::StructuredRefTarget> apply_structured_ref(std::string_view table,
                                                                  std::string_view /*column*/) const override {
    if (sheet_names::resolve_table(tables_, table) == index_) {
      return parser::StructuredRefTarget{new_name_, {}};
    }
    return parser::StructuredRefTarget{table, {}};
  }

 private:
  const std::vector<TableMetadata>& tables_;
  std::size_t index_;
  std::string_view new_name_;
};

}  // namespace

Expected<void, Error> Workbook::rename_table(std::size_t index, std::string name, std::string display_name) {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  if (index >= tables_.size()) {
    return make_error(FormulonErrorCode::kInvalidArgument, "index out of range",
                      "index=" + std::to_string(index) + " table_count=" + std::to_string(tables_.size()));
  }
  RETURN_IF_ERROR(check_table_name_syntax(*this, name, display_name, index));
  RETURN_IF_ERROR(check_table_name_available(*this, name, display_name, index));
  if (name == tables_[index].name && display_name == tables_[index].display_name) {
    return Expected<void, Error>::Ok();
  }
  const std::vector<std::string> new_table_names{name, display_name};
  const std::vector<eval::CellNodeId> newly_resolved =
      unresolved_table_reference_formula_cells(sheets_, *this, new_table_names);
  const eval::RecalcEngine::LockedMutator mutator = engine_->locked_mutator();
  const TableRenameTransform transform(tables_, index, display_name);
  RETURN_IF_ERROR(chart_ref::rewrite_all(*this, transform));
  rewrite_workbook_references(*this, sheets_, defined_names_, tables_, pivot_caches_, transform, mutator,
                              kept_tree_bytes_, {}, {}, {}, FormulaRebind::kRespell);
  for (std::unique_ptr<pivot::PivotCache>& cache : pivot_caches_) {
    if (cache == nullptr) {
      continue;
    }
    pivot::WorksheetSource& source = cache->mutable_worksheet_source();
    if (!source.name.empty() && sheet_names::resolve_table(tables_, source.name) == index) {
      source.name = display_name;
    }
  }
  tables_[index].name = std::move(name);
  tables_[index].display_name = std::move(display_name);
  reindex_formulas_referencing_table(sheets_, mutator, *this, new_table_names, FormulaRebind::kRespell,
                                     &newly_resolved);
  return Expected<void, Error>::Ok();
}

namespace {

/// A column of a table and the name it takes; `column` is `sheet_names::kNotFound` for an unused entry.
struct ColumnRename {
  std::size_t column = sheet_names::kNotFound;
  std::string_view name;
};

/// Maps a structured reference through `tables[table]` naming a column of
/// `renames` (still under its old name) to the same reference naming that
/// column's new name, re-spelled in the stored form. Every column is found by
/// the names as they are before any of them changes, so a reference keeps its
/// column when one new name equals another column's old one.
class TableColumnRenameTransform final : public parser::RefTransform {
 public:
  TableColumnRenameTransform(const std::vector<TableMetadata>& tables, std::size_t table,
                             const std::array<ColumnRename, 2>& renames)
      : tables_(tables), table_(table), renames_(renames) {}

  std::optional<parser::Reference> apply(const parser::Reference& ref) const override { return ref; }

  std::optional<parser::StructuredRefTarget> apply_structured_ref(std::string_view table,
                                                                  std::string_view column) const override {
    if (sheet_names::resolve_table(tables_, table) != table_) {
      return parser::StructuredRefTarget{table, {}};
    }
    std::optional<parser::StructuredRefPayload> payload = parser::parse_structured_ref_payload_text(column);
    if (!payload) {
      return parser::StructuredRefTarget{table, {}};
    }
    bool renamed = false;
    for (std::string& name : payload->columns) {
      const std::size_t at = sheet_names::resolve_named(tables_[table_].columns, name);
      for (const ColumnRename& rename : renames_) {
        if (at != sheet_names::kNotFound && at == rename.column) {
          name.assign(rename.name);
          renamed = true;
        }
      }
    }
    if (!renamed) {
      return parser::StructuredRefTarget{table, {}};
    }
    return parser::StructuredRefTarget{table, parser::stored_payload(*payload)};
  }

 private:
  const std::vector<TableMetadata>& tables_;
  std::size_t table_;
  std::array<ColumnRename, 2> renames_;
};

}  // namespace

Expected<std::string, Error> Workbook::rename_table_column(std::size_t table, std::size_t column,
                                                           std::string_view name) {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  if (table >= tables_.size()) {
    return make_error(FormulonErrorCode::kInvalidArgument, "table index out of range",
                      "table=" + std::to_string(table) + " table_count=" + std::to_string(tables_.size()));
  }
  std::vector<TableColumn>& columns = tables_[table].columns;
  if (column >= columns.size()) {
    return make_error(FormulonErrorCode::kInvalidArgument, "column index out of range",
                      "column=" + std::to_string(column) + " column_count=" + std::to_string(columns.size()));
  }
  std::vector<std::string> others;
  others.reserve(columns.size());
  for (std::size_t i = 0; i < columns.size(); ++i) {
    if (i != column) {
      others.push_back(columns[i].name);
    }
  }
  // An empty header takes `<word>N` from N = 1. Of a colliding pair the column further right takes `<its name>N`
  // from N = 2: the written column, or the other one when it lies to the right. A loaded table that already holds
  // a name twice is judged by its leftmost collider alone.
  std::string final_name(name);
  std::size_t right_collider = sheet_names::kNotFound;
  if (name.empty()) {
    final_name = detail::first_free_numbered_name(new_workbook_defaults(excel_profile_.locale).column_word, 1U, others);
  } else {
    for (std::size_t i = 0; i < columns.size(); ++i) {
      if (i != column && sheet_names::write_collides(columns[i].name, name)) {
        if (i < column) {
          final_name = detail::first_free_numbered_name(name, 2U, others);
        } else {
          right_collider = i;
        }
        break;
      }
    }
  }

  // The collider's number is the lowest free among the names as they are after the write.
  std::string collider_name;
  if (right_collider != sheet_names::kNotFound) {
    std::vector<std::string> taken;
    taken.reserve(columns.size());
    for (std::size_t i = 0; i < columns.size(); ++i) {
      if (i != right_collider) {
        taken.push_back(i == column ? final_name : columns[i].name);
      }
    }
    collider_name = detail::first_free_numbered_name(columns[right_collider].name, 2U, taken);
  }
  const std::array<ColumnRename, 2> renames = {ColumnRename{column, final_name},
                                               ColumnRename{right_collider, collider_name}};

  const eval::RecalcEngine::LockedMutator mutator = engine_->locked_mutator();
  const bool renamed = right_collider != sheet_names::kNotFound || final_name != columns[column].name;
  if (renamed) {
    // One pass maps both columns, so no reference meets a table holding one name twice.
    const TableColumnRenameTransform transform(tables_, table, renames);
    const bool defined_names_changed = rewrite_workbook_references(
        *this, sheets_, defined_names_, tables_, pivot_caches_, transform, mutator, kept_tree_bytes_, {}, {}, {});
    RETURN_IF_ERROR(chart_ref::rewrite_all(*this, transform));
    for (const ColumnRename& rename : renames) {
      if (rename.column != sheet_names::kNotFound) {
        columns[rename.column].name.assign(rename.name);
      }
    }
    if (defined_names_changed) {
      mark_all_formulas_dirty_locked(sheets_, mutator);
    }
  }
  const std::optional<MergeRange> rect = parse_a1_rectangle(tables_[table].ref);
  if (tables_[table].header_row && rect.has_value() && tables_[table].sheet_index < sheets_.size()) {
    for (const ColumnRename& rename : renames) {
      if (rename.column != sheet_names::kNotFound) {
        const std::uint32_t header_col = rect->first_col + static_cast<std::uint32_t>(rename.column);
        put_cell_text_locked(tables_[table].sheet_index, rect->first_row, header_col, rename.name);
      }
    }
  }
  if (renamed) {
    reindex_formulas_referencing_table(sheets_, mutator, *this, {tables_[table].name, tables_[table].display_name});
  }
  return final_name;
}

namespace detail {

void reset_table_auto_filter(TableMetadata& table) {
  std::string escaped_ref;
  io::AppendXmlAttrEscaped(escaped_ref, table.ref);
  table.auto_filter_xml.set(io::auto_filter_from_xml("<autoFilter ref=\"" + escaped_ref + "\"/>"));
}

std::string totals_subtotal_formula(const TableMetadata& table, std::size_t column, int code) {
  parser::StructuredRefPayload payload;
  payload.columns.push_back(table.columns[column].name);
  return "=SUBTOTAL(" + std::to_string(code) + "," + table.display_name + "[" + parser::stored_payload(payload) + "])";
}

std::string first_free_numbered_name(std::string_view stem, std::size_t first, const std::vector<std::string>& names) {
  for (std::size_t n = first;; ++n) {
    std::string candidate(stem);
    candidate += std::to_string(n);
    if (!sheet_names::write_collides(names, candidate, sheet_names::kNotFound)) {
      return candidate;
    }
  }
}

void name_new_table_columns(std::vector<std::string>& names, std::string_view column_word) {
  std::vector<std::string> reserved = names;
  for (std::size_t i = 0; i < names.size(); ++i) {
    const bool blank = names[i].empty();
    bool repeats = false;
    for (std::size_t j = 0; j < i && !blank && !repeats; ++j) {
      repeats = sheet_names::write_collides(names[j], names[i]);
    }
    if (blank || repeats) {
      names[i] = blank ? first_free_numbered_name(column_word, 1U, reserved)
                       : first_free_numbered_name(names[i], 2U, reserved);
      reserved.push_back(names[i]);
    }
  }
}

std::string next_table_column_name(std::string_view left_name, std::string_view column_word,
                                   const std::vector<std::string>& taken) {
  std::size_t stem = left_name.size();
  while (stem > 0U && strings::is_ascii_digit(left_name[stem - 1U])) {
    --stem;
  }
  if (stem == left_name.size()) {
    return first_free_numbered_name(column_word, 1U, taken);
  }
  // Counts the trailing digits on in place, so leading zeros keep the width.
  std::string next(left_name);
  std::size_t at = next.size();
  while (at > stem && next[at - 1U] == '9') {
    next[--at] = '0';
  }
  if (at > stem) {
    ++next[at - 1U];
  } else {
    next.insert(stem, 1U, '1');
  }
  if (!sheet_names::write_collides(taken, next, sheet_names::kNotFound)) {
    return next;
  }
  return first_free_numbered_name(left_name, 2U, taken);
}

void add_table_columns_locked(TableMetadata& table, std::size_t offset, std::uint32_t count, const MergeRange& rect,
                              Sheet& sheet, std::size_t sheet_index, const eval::RecalcEngine::LockedMutator& mutator,
                              std::string_view column_word) {
  offset = std::min(offset, table.columns.size());
  std::uint32_t next_id = next_table_column_id(table);
  std::vector<std::string> taken;
  taken.reserve(table.columns.size() + count);
  for (const TableColumn& column : table.columns) {
    taken.push_back(column.name);
  }
  std::string left = offset == 0U ? std::string() : table.columns[offset - 1U].name;
  std::vector<TableColumn> added;
  added.reserve(count);
  for (std::uint32_t i = 0; i < count; ++i) {
    TableColumn column;
    column.id = next_id++;
    column.name = next_table_column_name(left, column_word, taken);
    taken.push_back(column.name);
    left = column.name;
    if (table.header_row) {
      const std::uint32_t col = rect.first_col + static_cast<std::uint32_t>(offset) + i;
      sheet.set_cell_text(rect.first_row, col, column.name);
      mark_dependents_dirty(mutator, make_node(sheet_index, rect.first_row, col));
    }
    added.push_back(std::move(column));
  }
  table.columns.insert(table.columns.begin() + static_cast<std::ptrdiff_t>(offset),
                       std::make_move_iterator(added.begin()), std::make_move_iterator(added.end()));
}

void fill_calculated_columns_locked(const Workbook& wb, Sheet& sheet, const eval::RecalcEngine::LockedMutator& mutator,
                                    const TableMetadata& table, std::uint32_t first_row, std::uint32_t last_row,
                                    std::size_t first_column, std::size_t last_column) {
  const std::optional<MergeRange> rect = parse_a1_rectangle(table.ref);
  if (!rect.has_value() || first_row > last_row) {
    return;
  }
  // The stored formula reads as entered in the first data row.
  const std::uint32_t anchor_row = rect->first_row + (table.header_row ? 1U : 0U);
  Arena formula_arena;
  Arena shift_arena;
  for (std::size_t i = first_column; i <= last_column && i < table.columns.size(); ++i) {
    const TableColumn& column = table.columns[i];
    if (column.calculated_column_formula.empty()) {
      continue;
    }
    const parser::AstNode* root = parse_calculated_column(column, wb.held_prefix_filter(), formula_arena);
    if (root == nullptr) {
      continue;
    }
    const std::uint32_t col = rect->first_col + static_cast<std::uint32_t>(i);
    const std::uint32_t block = column.calculated_column_formula_array ? 1U : 0U;
    for (std::uint32_t row = first_row; row <= last_row; ++row) {
      shift_arena.reset();
      const parser::AstNode* shifted = parser::shift_relative_refs(
          *root, shift_arena, static_cast<std::int32_t>(row) - static_cast<std::int32_t>(anchor_row), 0);
      if (shifted == nullptr) {
        continue;
      }
      sheet.set_cell_formula(row, col, "=" + parser::format_formula(*shifted));
      sheet.set_cell_array_block(row, col, block, block);
      const eval::CellNodeId node = make_node(table.sheet_index, row, col);
      mutator.register_formula(node, *shifted, wb);
      mutator.mark_dirty(node);
      mark_dependents_dirty(mutator, node);
    }
  }
}

void shift_calculated_column_anchor(TableMetadata& table, std::int32_t row_delta,
                                    Workbook::PrefixFilter strips_prefix) {
  Arena formula_arena;
  Arena shift_arena;
  for (TableColumn& column : table.columns) {
    if (column.calculated_column_formula.empty()) {
      continue;
    }
    const parser::AstNode* root = parse_calculated_column(column, strips_prefix, formula_arena);
    if (root == nullptr) {
      continue;
    }
    shift_arena.reset();
    const parser::AstNode* shifted = parser::shift_relative_refs(*root, shift_arena, row_delta, 0);
    if (shifted != nullptr) {
      column.calculated_column_formula = parser::format_formula(*shifted);
    }
  }
}

namespace {

// A criterion and a sort condition follow their sheet column through a change of the table's columns; those whose
// column the table no longer covers go, and the sort state goes with the last of its conditions.
void retarget_table_filter_columns(AutoFilter& filter, std::uint32_t first_col, std::uint32_t last_col) {
  const std::uint32_t old_first = filter.range.first_col;
  if (old_first == first_col && filter.range.last_col == last_col) {
    return;
  }
  std::vector<FilterColumn> kept;
  kept.reserve(filter.columns.size());
  for (FilterColumn& col : filter.columns) {
    const std::uint64_t absolute = static_cast<std::uint64_t>(old_first) + col.col_id;
    if (absolute < first_col || absolute > last_col) {
      continue;
    }
    col.col_id = static_cast<std::uint32_t>(absolute - first_col);
    kept.push_back(std::move(col));
  }
  filter.columns = std::move(kept);
  if (!filter.sort) {
    return;
  }
  std::vector<SortCondition>& conditions = filter.sort->conditions;
  const bool had_conditions = !conditions.empty();
  conditions.erase(std::remove_if(conditions.begin(), conditions.end(),
                                  [&](const SortCondition& cond) {
                                    return cond.ref.last_col < first_col || cond.ref.first_col > last_col;
                                  }),
                   conditions.end());
  MergeRange& sort_ref = filter.sort->ref;
  if ((had_conditions && conditions.empty()) || sort_ref.last_col < first_col || sort_ref.first_col > last_col) {
    filter.sort.reset();
    return;
  }
  sort_ref.first_col = std::max(sort_ref.first_col, first_col);
  sort_ref.last_col = std::min(sort_ref.last_col, last_col);
}

}  // namespace

void finish_table_extent_change_locked(Workbook& wb, std::vector<Sheet>& sheets,
                                       const eval::RecalcEngine::LockedMutator& mutator,
                                       const DefinedNameTable& defined_names, std::size_t index) {
  TableMetadata& table = wb.mutable_tables()[index];
  table.insert_row = false;
  table.insert_row_shift = false;
  const std::optional<MergeRange> rect = parse_a1_rectangle(table.ref);
  if (AutoFilter* filter = table.auto_filter_xml.get(); filter != nullptr && !filter->is_opaque() && rect) {
    retarget_table_filter_columns(*filter, rect->first_col, rect->last_col);
    filter->range = *rect;
    if (table.totals_row && rect->last_row > rect->first_row) {
      filter->range.last_row = rect->last_row - 1U;
    }
  }
  // Every structured reference into the table may resolve differently now.
  reindex_formulas_referencing_table(sheets, mutator, wb, {table.name, table.display_name});
  sync_table_spill_barriers_locked(sheets, mutator, wb.tables());
  mark_row_visibility_dependents_dirty_locked(sheets, mutator, defined_names);
}

bool cell_is_date_value(const StylesTable& styles, const CellXf* xf, ExcelProfile profile, const Value& value) {
  return value.is_number() && xf != nullptr &&
         chart_is_date_format(text_format::number_format_code_for_xf(styles, xf, profile));
}

bool cell_is_occupied(const Sheet& sheet, std::uint32_t row, std::uint32_t col) {
  const Cell* cell = sheet.cell_at(row, col);
  return (cell != nullptr && has_cell_content(*cell)) || sheet.committed_spill_footprint_covering(row, col).has_value();
}

}  // namespace detail

}  // namespace formulon
