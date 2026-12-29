//
// Calculated columns of tables. A column is marked by Excel's window rule
// when a table is created or resized over formulas, or explicitly through
// `Workbook::set_table_calculated_column`, which fills the column and may
// register a shared-formula group the `.xlsx` writer verifies at save. "Same
// formula" is R1C1 identity, judged as the formatted text of both formulas
// moved to one row, the mechanism the calculated-column fill uses.

// @size-budget: 6 KB

#include "table_calc_column.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <mutex>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "auto_filter.h"
#include "cell.h"
#include "eval/builtin_names.h"
#include "eval/recalc_engine.h"
#include "io/dynamic_array_formula.h"
#include "io/shared_formula_groups.h"
#include "io/styles_writer.h"
#include "merge_range.h"
#include "parser/ast.h"
#include "parser/ast_format.h"
#include "parser/ast_shift.h"
#include "parser/external_book_spelling.h"
#include "parser/parse_status.h"
#include "sheet.h"
#include "style_resolve.h"
#include "styles.h"
#include "table.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/formula_text.h"
#include "utils/status_macros.h"
#include "workbook.h"
#include "workbook_formula_index.h"
#include "workbook_internal.h"

namespace formulon {

namespace {

/// A table's data rows: `count` rows from `first`.
struct DataRows {
  std::uint32_t first = 0;
  std::uint32_t count = 0;

  std::uint32_t last() const noexcept { return first + count - 1U; }
};

DataRows data_rows_of(const TableMetadata& table, const MergeRange& rect) {
  const std::uint32_t first = rect.first_row + (table.header_row ? 1U : 0U);
  const std::uint32_t end = rect.last_row + 1U - (table.totals_row ? 1U : 0U);
  return DataRows{first, end > first ? end - first : 0U};
}

/// Whether `cell` holds a formula that is neither a legacy array block nor a
/// dynamic-array formula.
bool holds_plain_formula(const Cell* cell) {
  return cell != nullptr && !cell->formula_text.empty() && cell->array_block_rows == 0U && !cell->dynamic_array;
}

bool is_blank_cell(const Cell* cell) {
  return cell == nullptr || !has_cell_content(*cell);
}

/// `root` moved by `row_delta` rows and formatted, or nullopt when the move
/// collapses a reference off the grid (moving back does not restore `root`).
/// `arena` is scratch, reset here.
std::optional<std::string> moved_text(const parser::AstNode& root, std::int32_t row_delta, Arena& arena) {
  arena.reset();
  const parser::AstNode* moved = parser::shift_relative_refs(root, arena, row_delta, 0);
  if (moved == nullptr) {
    return std::nullopt;
  }
  const parser::AstNode* back = parser::shift_relative_refs(*moved, arena, -row_delta, 0);
  if (back == nullptr || parser::format_formula(*back) != parser::format_formula(root)) {
    return std::nullopt;
  }
  return parser::format_formula(*moved);
}

/// `table_rect`, refusing a `column` the table does not have.
Expected<MergeRange, Error> table_column_rect(const Workbook& wb, std::size_t sheet_index, std::size_t table_index,
                                              std::size_t column) {
  ASSIGN_OR_RETURN(const MergeRange rect, detail::table_rect(wb, sheet_index, table_index));
  const std::size_t columns = wb.tables()[table_index].columns.size();
  if (column >= columns) {
    return detail::invalid_argument("column index out of range",
                                    "column=" + std::to_string(column) + " column_count=" + std::to_string(columns));
  }
  return rect;
}

/// `formula` as entered in a calculated column's first data row, checked for a table that has `data_rows` data rows:
/// bound at (`bind_row`, `col`), which must lie inside the table, normalized and parsed into `arena`. Returns the
/// stored text in `*text` and its AST, or the refusal `set_table_calculated_column` reports.
Expected<const parser::AstNode*, Error> parse_calculated_formula(const Workbook& wb, std::size_t sheet_index,
                                                                 std::uint32_t bind_row, std::uint32_t col,
                                                                 std::uint32_t data_rows, std::string_view formula,
                                                                 Arena& arena, std::string* text) {
  const std::string_view body = strip_formula_prefix(formula);
  if (body.empty()) {
    return detail::invalid_argument("formula is empty");
  }
  *text = Workbook::normalize_formula_text(
      wb.bind_entered_structured_refs("=" + std::string(body), sheet_index, bind_row, col),
      Workbook::FormulaSource::kEntered);
  if (!wb.file_name().empty()) {
    *text = parser::bind_self_book_names(*text, wb.file_name());
  }
  parser::ParseFailure failure;
  const parser::AstNode* root =
      eval::parse_formula_entry_with_diagnostics(strip_formula_prefix(*text), arena, &failure);
  if (root == nullptr) {
    return make_error(parser::parse_error_status(failure.code), "formula does not parse", std::string(formula));
  }
  if (io::entered_as_dynamic_array(wb, sheet_index, *root)) {
    return detail::invalid_argument("formula must not be a dynamic-array formula", std::string(formula));
  }
  Arena shift_arena;
  if (data_rows > 1U && !moved_text(*root, static_cast<std::int32_t>(data_rows - 1U), shift_arena).has_value()) {
    return detail::invalid_argument("formula moves a reference off the grid", std::string(formula));
  }
  return root;
}

/// Replaces the shared-formula groups over a column's data `cells` with one group of `root`, stored as `text`, filled
/// down them, every cell a member, when Excel groups that fill (`io::excel_groups_formula` for a calculated-column
/// fill), it is not `array` (one array formula per cell) and it covers more than one cell (Excel saves a one-row
/// column's formula plain).
void regroup_calculated_column(Sheet& sheet, const MergeRange& cells, const parser::AstNode& root,
                               std::string_view text, bool array) {
  std::vector<SharedFormulaGroup>& groups = sheet.mutable_shared_formula_groups();
  groups.erase(std::remove_if(groups.begin(), groups.end(),
                              [&cells](const SharedFormulaGroup& group) { return intersects(group.ref, cells); }),
               groups.end());
  if (array || cells.first_row == cells.last_row ||
      !io::excel_groups_formula(root, text, io::SharedGroupSource::kCalculatedColumnFill)) {
    return;
  }
  groups.push_back(SharedFormulaGroup{cells});
  for (std::uint32_t row = cells.first_row; row <= cells.last_row; ++row) {
    sheet.set_cell_shared_formula_member(row, cells.first_col);
  }
}

/// Whether every data cell of column `col` in `rows` other than `skip` satisfies `keep`.
template <typename Pred>
bool other_data_cells_all(const Sheet& sheet, const DataRows& rows, std::uint32_t col, std::uint32_t skip, Pred keep) {
  for (std::uint32_t row = rows.first; row <= rows.last(); ++row) {
    if (row != skip && !keep(row, sheet.cell_at(row, col))) {
      return false;
    }
  }
  return true;
}

// The parsed calculated-column formula of `column` in `arena`, or nullptr when it does not parse.
const parser::AstNode* parse_calculated_column(const TableColumn& column, Workbook::PrefixFilter strips_prefix,
                                               Arena& arena) {
  const std::string text = Workbook::normalize_formula_text("=" + column.calculated_column_formula,
                                                            Workbook::FormulaSource::kRendered, strips_prefix);
  return parse_stored_formula(text, arena);
}

// Whether an `array` calculated column of `table` holds dynamic-array formulas rather than one-cell legacy arrays, read
// off its first formula cell outside rows `skip_first`..`skip_last`.
bool holds_dynamic_formulas(const Sheet& sheet, const DataRows& rows, std::uint32_t col, std::uint32_t skip_first,
                            std::uint32_t skip_last) {
  for (std::uint32_t at = 0; at < rows.count; ++at) {
    const std::uint32_t row = rows.first + at;
    const Cell* cell = row >= skip_first && row <= skip_last ? nullptr : sheet.cell_at(row, col);
    if (cell != nullptr && !cell->formula_text.empty()) {
      return cell->dynamic_array;
    }
  }
  return false;
}

}  // namespace

namespace detail {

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
    const bool dynamic = column.calculated_column_formula_array &&
                         holds_dynamic_formulas(sheet, data_rows_of(table, *rect), col, first_row, last_row);
    const std::uint32_t block = column.calculated_column_formula_array && !dynamic ? 1U : 0U;
    for (std::uint32_t row = first_row; row <= last_row; ++row) {
      shift_arena.reset();
      const parser::AstNode* shifted = parser::shift_relative_refs(
          *root, shift_arena, static_cast<std::int32_t>(row) - static_cast<std::int32_t>(anchor_row), 0);
      if (shifted == nullptr) {
        continue;
      }
      sheet.set_cell_formula(row, col, "=" + parser::format_formula(*shifted));
      sheet.set_cell_array_block(row, col, block, block);
      sheet.set_cell_dynamic_array(row, col, dynamic);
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

}  // namespace detail

std::optional<std::string> infer_calculated_column(const Sheet& sheet, const TableMetadata& table, std::size_t column) {
  const std::optional<MergeRange> rect = parse_a1_rectangle(table.ref);
  if (!rect.has_value() || column >= table.columns.size() ||
      column > static_cast<std::size_t>(rect->last_col - rect->first_col)) {
    return std::nullopt;
  }
  const DataRows rows = data_rows_of(table, *rect);
  if (rows.count == 0U) {
    return std::nullopt;
  }
  const std::uint32_t col = rect->first_col + static_cast<std::uint32_t>(column);
  const std::uint32_t last = rows.last();
  const Cell* last_cell = sheet.cell_at(last, col);
  if (!holds_plain_formula(last_cell)) {
    return std::nullopt;
  }
  Arena last_arena;
  const parser::AstNode* formula = cell_formula_root(*last_cell, last_arena);
  if (formula == nullptr) {
    return std::nullopt;
  }
  const std::string target = parser::format_formula(*formula);
  const std::uint32_t window = std::min<std::uint32_t>(5U, rows.count);
  Arena row_arena;
  Arena shift_arena;
  std::uint32_t matches = 1U;
  for (std::uint32_t row = last - window + 1U; row < last; ++row) {
    const Cell* cell = sheet.cell_at(row, col);
    if (!holds_plain_formula(cell)) {
      continue;
    }
    const parser::AstNode* root = cell_formula_root(*cell, row_arena);
    if (root == nullptr) {
      continue;
    }
    const std::optional<std::string> moved = moved_text(*root, static_cast<std::int32_t>(last - row), shift_arena);
    if (moved.has_value() && *moved == target) {
      ++matches;
    }
  }
  if (matches + 1U < window) {
    return std::nullopt;
  }
  return moved_text(*formula, -static_cast<std::int32_t>(last - rows.first), shift_arena);
}

Expected<std::string, Error> Workbook::check_table_calculated_formula(std::size_t sheet_index, std::size_t table_index,
                                                                      std::size_t column, std::string_view formula,
                                                                      std::uint32_t first_data_row,
                                                                      std::uint32_t last_data_row) const {
  ASSIGN_OR_RETURN(const MergeRange rect, table_column_rect(*this, sheet_index, table_index, column));
  const DataRows current = data_rows_of(tables_[table_index], rect);
  // The table still has its current range, which the binder looks the cell up in.
  const std::uint32_t bind_row = current.count > 0U ? current.first : rect.first_row;
  const std::uint32_t rows = last_data_row >= first_data_row ? last_data_row - first_data_row + 1U : 0U;
  Arena arena;
  std::string text;
  ASSIGN_OR_RETURN(
      const parser::AstNode* root,
      parse_calculated_formula(*this, sheet_index, bind_row, rect.first_col + static_cast<std::uint32_t>(column), rows,
                               formula, arena, &text));
  return parser::format_formula(*root);
}

Expected<void, Error> Workbook::set_table_calculated_column(std::size_t sheet_index, std::size_t table_index,
                                                            std::size_t column, std::string_view formula) {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  ASSIGN_OR_RETURN(const MergeRange rect, table_column_rect(*this, sheet_index, table_index, column));
  const DataRows rows = data_rows_of(tables_[table_index], rect);
  const std::uint32_t col = rect.first_col + static_cast<std::uint32_t>(column);
  // Bound inside the table, so an unqualified `[@x]` names it even with no data row.
  const std::uint32_t bind_row = rows.count > 0U ? rows.first : rect.first_row;
  Arena arena;
  std::string text;
  ASSIGN_OR_RETURN(const parser::AstNode* root,
                   parse_calculated_formula(*this, sheet_index, bind_row, col, rows.count, formula, arena, &text));

  const eval::RecalcEngine::LockedMutator mutator = engine_->locked_mutator();
  if (detail::MayNameExternalBook(text) || text.find('!') != std::string::npos) {
    bind_external_books_unlocked(*root);
  }
  TableMetadata& table = tables_[table_index];
  detail::set_calculated_column_formula(table.columns[column], parser::format_formula(*root));
  if (rows.count > 0U) {
    Sheet& sheet = sheets_[sheet_index];
    detail::fill_calculated_columns_locked(*this, sheet, mutator, table, rows.first, rows.last(), column, column);
    regroup_calculated_column(sheet, MergeRange{rows.first, col, rows.last(), col}, *root, text, false);
  }
  reindex_formulas_referencing_table(sheets_, mutator, *this, {table.name, table.display_name});
  return Expected<void, Error>::Ok();
}

Expected<MergeRange, Error> Workbook::follow_entered_table_formula(std::size_t sheet_index, std::uint32_t row,
                                                                   std::uint32_t col) {
  const MergeRange entered{row, col, row, col};
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  const std::optional<std::size_t> table_index = table_containing(sheet_index, row, col);
  if (!table_index) {
    return entered;
  }
  ASSIGN_OR_RETURN(const MergeRange rect, detail::table_rect(*this, sheet_index, *table_index));
  const DataRows rows = data_rows_of(tables_[*table_index], rect);
  Sheet& sheet = sheets_[sheet_index];
  const Cell* cell = sheet.cell_at(row, col);
  // A one-cell legacy array fills as one-cell arrays (measured).
  const bool one_cell_array = cell != nullptr && cell->array_block_rows == 1U && cell->array_block_cols == 1U;
  if (rows.count == 0U || row < rows.first || row > rows.last() || cell == nullptr || cell->formula_text.empty() ||
      (cell->array_block_rows != 0U && !one_cell_array)) {
    return entered;
  }
  Arena entered_arena;
  const parser::AstNode* root = cell_formula_root(*cell, entered_arena);
  if (root == nullptr) {
    return entered;
  }
  const std::string entered_text = cell->formula_text;
  // The formula moved to every data row; a move off the grid leaves the entry alone.
  std::vector<std::string> moved(rows.count);
  Arena shift_arena;
  for (std::uint32_t r = rows.first; r <= rows.last(); ++r) {
    std::optional<std::string> text =
        moved_text(*root, static_cast<std::int32_t>(r) - static_cast<std::int32_t>(row), shift_arena);
    if (!text.has_value()) {
      return entered;
    }
    moved[r - rows.first] = std::move(*text);
  }
  const std::string& mark = moved.front();
  const bool dynamic = cell->dynamic_array;
  const bool array = dynamic || one_cell_array;
  TableColumn& column = tables_[*table_index].columns[col - rect.first_col];
  if (one_cell_array && !column.calculated_column_formula.empty()) {
    return entered;
  }
  if (column.calculated_column_formula.empty()) {
    // An unmarked column fills only when every other data cell is blank.
    if (!other_data_cells_all(sheet, rows, col, row,
                              [](std::uint32_t, const Cell* other) { return is_blank_cell(other); })) {
      return entered;
    }
  } else {
    // A marked column takes a new formula only when every other data cell holds the mark.
    if (dynamic == column.calculated_column_formula_array && mark == column.calculated_column_formula) {
      return entered;
    }
    Arena other_arena;
    const std::string& current = column.calculated_column_formula;
    const bool current_array = column.calculated_column_formula_array;
    const auto holds_mark = [&](std::uint32_t r, const Cell* other) {
      if (other == nullptr || other->formula_text.empty() || other->array_block_rows != 0U ||
          other->dynamic_array != current_array) {
        return false;
      }
      const parser::AstNode* other_root = cell_formula_root(*other, other_arena);
      if (other_root == nullptr) {
        return false;
      }
      const std::optional<std::string> first =
          moved_text(*other_root, static_cast<std::int32_t>(rows.first) - static_cast<std::int32_t>(r), shift_arena);
      return first.has_value() && *first == current;
    };
    if (!other_data_cells_all(sheet, rows, col, row, holds_mark)) {
      return entered;
    }
  }

  column.calculated_column_formula = mark;
  column.calculated_column_formula_array = array;
  const std::uint32_t entered_xf = select_effective_xf(sheet, row, col).xf_index;
  const std::uint16_t num_fmt_id = entered_xf < styles_.cell_xfs.size() ? styles_.cell_xfs[entered_xf].num_fmt_id : 0U;
  // The column's differential format carries the entered cell's number format, in the locale's code.
  DifferentialFormat dxf;
  dxf.has_num_fmt = true;
  dxf.num_fmt_id = num_fmt_id;
  dxf.num_fmt_code = std::string(effective_num_fmt(styles_, num_fmt_id, excel_profile_).value_or("General"));
  column.data_dxf_id = io::intern_dxf(styles_, std::move(dxf));
  for (std::uint32_t r = rows.first; r <= rows.last(); ++r) {
    if (r == row) {
      continue;
    }
    const std::uint32_t block = one_cell_array ? 1U : 0U;
    put_cell_formula_locked(sheet_index, r, col, prepare_formula("=" + moved[r - rows.first], FormulaSource::kRendered),
                            block, block);
    // The filled cell shows the entered cell's number format, whatever it showed before.
    const std::uint32_t shown = select_effective_xf(sheet, r, col).xf_index;
    CellXf xf = shown < styles_.cell_xfs.size() ? styles_.cell_xfs[shown] : CellXf{};
    if (xf.num_fmt_id != num_fmt_id) {
      xf.num_fmt_id = num_fmt_id;
      xf.apply_number_format = true;
      set_cell_xf_index_locked(sheet_index, r, col, intern_cell_xf(styles_, std::move(xf)));
    }
  }
  const MergeRange cells{rows.first, col, rows.last(), col};
  regroup_calculated_column(sheet, cells, *root, entered_text, array);
  const TableMetadata& table = tables_[*table_index];
  reindex_formulas_referencing_table(sheets_, engine_->locked_mutator(), *this, {table.name, table.display_name});
  return cells;
}

Expected<void, Error> Workbook::clear_table_calculated_column(std::size_t sheet_index, std::size_t table_index,
                                                              std::size_t column) {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  RETURN_IF_ERROR(table_column_rect(*this, sheet_index, table_index, column));
  TableMetadata& table = tables_[table_index];
  detail::set_calculated_column_formula(table.columns[column], std::string());
  reindex_formulas_referencing_table(sheets_, engine_->locked_mutator(), *this, {table.name, table.display_name});
  return Expected<void, Error>::Ok();
}

Expected<void, Error> Workbook::drop_calculated_column_if_empty(std::size_t sheet_index, std::size_t table_index,
                                                                std::size_t column) {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  ASSIGN_OR_RETURN(const MergeRange rect, table_column_rect(*this, sheet_index, table_index, column));
  TableMetadata& table = tables_[table_index];
  const DataRows rows = data_rows_of(table, rect);
  if (rows.count == 0U || table.columns[column].calculated_column_formula.empty()) {
    return Expected<void, Error>::Ok();
  }
  const Sheet& sheet = sheets_[sheet_index];
  const std::uint32_t col = rect.first_col + static_cast<std::uint32_t>(column);
  for (std::uint32_t row = rows.first; row <= rows.last(); ++row) {
    if (!is_blank_cell(sheet.cell_at(row, col))) {
      return Expected<void, Error>::Ok();
    }
  }
  detail::set_calculated_column_formula(table.columns[column], std::string());
  reindex_formulas_referencing_table(sheets_, engine_->locked_mutator(), *this, {table.name, table.display_name});
  return Expected<void, Error>::Ok();
}

void Workbook::decide_block_calculated_columns(std::size_t sheet_index, const MergeRange& block) {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  if (sheet_index >= sheets_.size()) {
    return;
  }
  const Sheet& sheet = sheets_[sheet_index];
  Arena root_arena;
  Arena shift_arena;
  for (TableMetadata& table : tables_) {
    const std::optional<MergeRange> rect = detail::table_rect_on_sheet(table, sheet_index);
    if (!rect.has_value()) {
      continue;
    }
    const DataRows rows = data_rows_of(table, *rect);
    // A one-data-row column is decided by the single entry that wrote it.
    if (rows.count < 2U || rows.first < block.first_row || rows.last() > block.last_row) {
      continue;
    }
    bool changed = false;
    for (std::uint32_t col = std::max(rect->first_col, block.first_col);
         col <= std::min(rect->last_col, block.last_col); ++col) {
      // The formula every data cell holds, moved to the first data row; nullopt once one differs.
      std::optional<std::string> mark;
      for (std::uint32_t r = rows.first; r <= rows.last(); ++r) {
        const Cell* cell = sheet.cell_at(r, col);
        root_arena.reset();
        const parser::AstNode* root = holds_plain_formula(cell) ? cell_formula_root(*cell, root_arena) : nullptr;
        std::optional<std::string> moved =
            root == nullptr
                ? std::nullopt
                : moved_text(*root, static_cast<std::int32_t>(rows.first) - static_cast<std::int32_t>(r), shift_arena);
        if (!moved.has_value() || (r != rows.first && *moved != *mark)) {
          mark.reset();
          break;
        }
        mark = std::move(moved);
      }
      TableColumn& column = table.columns[col - rect->first_col];
      std::string decided = mark.value_or(std::string());
      if (decided != column.calculated_column_formula || column.calculated_column_formula_array) {
        detail::set_calculated_column_formula(column, std::move(decided));
        changed = true;
      }
    }
    if (changed) {
      reindex_formulas_referencing_table(sheets_, engine_->locked_mutator(), *this, {table.name, table.display_name});
    }
  }
}

Expected<void, Error> Workbook::infer_table_calculated_columns(std::size_t sheet_index, std::size_t table_index,
                                                               std::uint32_t first_new_row) {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  ASSIGN_OR_RETURN(const MergeRange rect, detail::table_rect(*this, sheet_index, table_index));
  TableMetadata& table = tables_[table_index];
  const DataRows rows = data_rows_of(table, rect);
  Sheet& sheet = sheets_[sheet_index];
  const eval::RecalcEngine::LockedMutator mutator = engine_->locked_mutator();
  for (std::size_t column = 0; column < table.columns.size(); ++column) {
    TableColumn& entry = table.columns[column];
    if (entry.calculated_column_formula.empty()) {
      if (std::optional<std::string> inferred = infer_calculated_column(sheet, table, column)) {
        detail::set_calculated_column_formula(entry, std::move(*inferred));
      }
      continue;
    }
    // Each run of blank cells among the added data rows takes the column's formula.
    const std::uint32_t col = rect.first_col + static_cast<std::uint32_t>(column);
    for (std::uint32_t row = std::max(rows.first, first_new_row); rows.count > 0U && row <= rows.last(); ++row) {
      if (!is_blank_cell(sheet.cell_at(row, col))) {
        continue;
      }
      std::uint32_t run_last = row;
      while (run_last < rows.last() && is_blank_cell(sheet.cell_at(run_last + 1U, col))) {
        ++run_last;
      }
      detail::fill_calculated_columns_locked(*this, sheet, mutator, table, row, run_last, column, column);
      row = run_last;
    }
  }
  return Expected<void, Error>::Ok();
}

}  // namespace formulon
