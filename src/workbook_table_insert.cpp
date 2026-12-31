// Table.insertRows / Table.insertColumns: a band insert over the table's own
// columns (rows), then the table's extent, column entries and calculated
// columns brought in line with it.

#include <cstddef>
#include <cstdint>
#include <mutex>
#include <optional>
#include <string>
#include <utility>
#include <vector>

#include "auto_filter.h"
#include "eval/recalc_engine.h"
#include "merge_range.h"
#include "new_workbook_defaults.h"
#include "sheet.h"
#include "sheet_metadata.h"
#include "table.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/status_macros.h"
#include "workbook.h"
#include "workbook_internal.h"

namespace formulon {

Expected<void, Error> Workbook::check_table_insert_span(std::size_t sheet_index, std::size_t table_index,
                                                        std::uint32_t first, std::uint32_t last, bool rows) const {
  ASSIGN_OR_RETURN(const MergeRange rect, detail::table_rect(*this, sheet_index, table_index));
  const TableMetadata& table = tables_[table_index];
  const std::uint64_t start = rows ? static_cast<std::uint64_t>(rect.first_row) + (table.header_row ? 1U : 0U)
                                   : static_cast<std::uint64_t>(rect.first_col);
  const std::uint64_t end = rows ? static_cast<std::uint64_t>(rect.last_row) + 1U - (table.totals_row ? 1U : 0U)
                                 : static_cast<std::uint64_t>(rect.last_col) + 1U;
  if (rows && end < start) {
    return detail::invalid_argument("table has no room for its header and totals rows", "ref=" + table.ref);
  }
  const std::uint64_t count = end - start;
  const std::uint64_t insertion_start = start + first;
  const std::uint64_t table_last = rows ? rect.last_row : rect.last_col;
  const std::uint64_t axis_extent = rows ? Sheet::kMaxRows : Sheet::kMaxCols;
  const char* const noun = rows ? "row" : "column";
  if (first > count) {
    return make_error(FormulonErrorCode::kIndexOutOfRange,
                      "first " + std::to_string(first) + " is out of range (" + std::to_string(count) + " " + noun +
                          (count == 1U ? ")" : "s)"),
                      "first=" + std::to_string(first));
  }
  if (last < first) {
    return detail::invalid_argument("last " + std::to_string(last) + " is before first " + std::to_string(first),
                                    "first=" + std::to_string(first) + " last=" + std::to_string(last));
  }
  const std::uint64_t length = static_cast<std::uint64_t>(last) - first + 1U;
  if (insertion_start >= axis_extent) {
    return make_error(FormulonErrorCode::kPreconditionFailed,
                      "first " + std::to_string(first) + " is outside the grid");
  }
  if (insertion_start + length > axis_extent) {
    return detail::invalid_argument("last " + std::to_string(last) + " is outside the grid",
                                    "last=" + std::to_string(last));
  }
  if (table_last + length >= axis_extent) {
    return make_error(FormulonErrorCode::kPreconditionFailed, "last would push the table off the grid");
  }
  return Expected<void, Error>::Ok();
}

Expected<void, Error> Workbook::insert_table_rows(std::size_t sheet_index, std::size_t table_index, std::uint32_t first,
                                                  std::uint32_t last) {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  RETURN_IF_ERROR(check_table_insert_span(sheet_index, table_index, first, last, true));
  const MergeRange rect = detail::table_rect(*this, sheet_index, table_index).value();
  const std::uint64_t first_data =
      static_cast<std::uint64_t>(rect.first_row) + (tables_[table_index].header_row ? 1U : 0U);
  const std::uint64_t start = first_data + first;
  const std::uint32_t count = static_cast<std::uint32_t>(static_cast<std::uint64_t>(last) - first + 1U);
  const std::uint32_t band_first = static_cast<std::uint32_t>(start);
  std::vector<std::string> formulas;
  if (first == 0U) {
    for (const TableColumn& column : tables_[table_index].columns) {
      formulas.push_back(column.calculated_column_formula);
    }
  }
  RETURN_IF_ERROR(apply_band_edit_locked(
      sheet_index, MergeRange{band_first, rect.first_col, band_first + count - 1U, rect.last_col}, CellShift::kDown,
      /*is_delete=*/false));

  // The band edit fills the inserted rows itself when its rewrite grew the table.
  TableMetadata& table = tables_[table_index];
  const std::optional<MergeRange> rewritten = parse_a1_rectangle(table.ref);
  const bool filled =
      rewritten.has_value() && rewritten->first_row == rect.first_row && rewritten->last_row > rect.last_row;
  // Excel leaves the calculated columns' formulas as they are when rows go in before the first one.
  for (std::size_t i = 0; i < formulas.size() && i < table.columns.size(); ++i) {
    table.columns[i].calculated_column_formula = std::move(formulas[i]);
  }
  detail::set_table_ref(table, MergeRange{rect.first_row, rect.first_col, rect.last_row + count, rect.last_col});
  const eval::RecalcEngine::LockedMutator mutator = engine_->locked_mutator();
  if (!filled || first == 0U) {
    detail::fill_calculated_columns_locked(*this, sheets_[sheet_index], mutator, table, band_first,
                                           band_first + count - 1U, 0U, table.columns.size() - 1U);
  }
  detail::finish_table_extent_change_locked(*this, sheets_, mutator, defined_names_, table_index);
  return Expected<void, Error>::Ok();
}

Expected<void, Error> Workbook::insert_table_columns(std::size_t sheet_index, std::size_t table_index,
                                                     std::uint32_t first, std::uint32_t last) {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  RETURN_IF_ERROR(check_table_insert_span(sheet_index, table_index, first, last, false));
  const MergeRange rect = detail::table_rect(*this, sheet_index, table_index).value();
  const std::uint64_t start = static_cast<std::uint64_t>(rect.first_col) + first;
  const std::uint32_t count = static_cast<std::uint32_t>(static_cast<std::uint64_t>(last) - first + 1U);
  const std::uint32_t band_first = static_cast<std::uint32_t>(start);
  const std::size_t columns_before = tables_[table_index].columns.size();
  RETURN_IF_ERROR(apply_band_edit_locked(
      sheet_index, MergeRange{rect.first_row, band_first, rect.last_row, band_first + count - 1U}, CellShift::kRight,
      /*is_delete=*/false));

  // The band edit adds the entries itself when the insert fell inside the table.
  TableMetadata& table = tables_[table_index];
  const MergeRange grown{rect.first_row, rect.first_col, rect.last_row, rect.last_col + count};
  detail::set_table_ref(table, grown);
  const eval::RecalcEngine::LockedMutator mutator = engine_->locked_mutator();
  if (table.columns.size() == columns_before) {
    detail::add_table_columns_locked(table, first, count, grown, sheets_[sheet_index], sheet_index, mutator,
                                     new_workbook_defaults(excel_profile_.locale).column_word);
  }
  detail::finish_table_extent_change_locked(*this, sheets_, mutator, defined_names_, table_index);
  return Expected<void, Error>::Ok();
}

}  // namespace formulon
