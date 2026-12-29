// Table column names: renaming a column, and naming the columns a table is created or grown with.

#include <algorithm>
#include <array>
#include <cstddef>
#include <cstdint>
#include <mutex>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "auto_filter.h"
#include "chart/chart_ref.h"
#include "eval/recalc_engine.h"
#include "merge_range.h"
#include "new_workbook_defaults.h"
#include "parser/ref_transforms.h"
#include "parser/reference.h"
#include "parser/structured_ref_payload.h"
#include "sheet.h"
#include "sheet_name.h"
#include "table.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/strings.h"
#include "workbook.h"
#include "workbook_formula_index.h"
#include "workbook_internal.h"
#include "workbook_ref_rewrite.h"

namespace formulon {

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
    chart_ref::rewrite_all(*this, transform);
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
      const eval::CellNodeId node = make_node(sheet_index, rect.first_row, col);
      if (const Cell* previous = sheet.cell_at(rect.first_row, col);
          previous != nullptr && !previous->formula_text.empty()) {
        mutator.clear_cell_dependencies(node, /*registered_formula_removed=*/true, eval::FormulaText::kRemoved, sheet);
      }
      sheet.set_cell_text(rect.first_row, col, column.name);
      mark_dependents_dirty(mutator, node);
    }
    added.push_back(std::move(column));
  }
  table.columns.insert(table.columns.begin() + static_cast<std::ptrdiff_t>(offset),
                       std::make_move_iterator(added.begin()), std::make_move_iterator(added.end()));
}

}  // namespace detail

}  // namespace formulon
