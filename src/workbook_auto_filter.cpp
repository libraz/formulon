//
// Workbook AutoFilter mutation for sheets and tables, keeping the hidden
// `_FilterDatabase` defined name and the row-visibility dependents in step.

#include <cstddef>
#include <cstdint>
#include <mutex>
#include <string>
#include <string_view>
#include <utility>

#include "auto_filter.h"
#include "defined_name.h"
#include "eval/recalc_engine.h"
#include "io/auto_filter_xml.h"
#include "io/xml_utils.h"
#include "parser/ast_format.h"
#include "sheet.h"
#include "table.h"
#include "utils/a1_ref.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/status_macros.h"
#include "workbook.h"
#include "workbook_formula_index.h"
#include "workbook_internal.h"
#include "workbook_sheet_mutation.h"

namespace formulon {
namespace {
using detail::defined_name_index;
using detail::kFilterDatabaseName;

// Range check for a mutator addressing one table.
Expected<void, Error> check_table_index(std::size_t table_index, std::size_t table_count) {
  if (table_index >= table_count) {
    return make_error(FormulonErrorCode::kInvalidArgument, "table_index is out of range",
                      "table_index=" + std::to_string(table_index));
  }
  return Expected<void, Error>::Ok();
}

}  // namespace

namespace {

/// `Sheet1!$B$2:$F$12`, quoting the sheet name where Excel would.
std::string filter_database_formula(std::string_view sheet_name, const MergeRange& range) {
  std::string out;
  parser::append_sheet_name(sheet_name, false, out);
  out.push_back('!');
  const auto append_cell = [&out](std::uint32_t row, std::uint32_t col) {
    a1::append_a1(out, row, col, /*absolute=*/true);
  };
  append_cell(range.first_row, range.first_col);
  out.push_back(':');
  append_cell(range.last_row, range.last_col);
  return out;
}

}  // namespace

Expected<void, Error> Workbook::set_sheet_auto_filter(std::size_t sheet_index, AutoFilter filter) {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  RETURN_IF_ERROR(check_sheet_index(sheet_index, sheets_.size()));
  RETURN_IF_ERROR(validate_auto_filter_entry(filter));
  std::string formula = filter_database_formula(sheets_[sheet_index].name(), filter.range);
  sheets_[sheet_index].set_auto_filter(std::move(filter));
  const auto scope = static_cast<std::int32_t>(sheet_index);
  const std::size_t index = defined_name_index(defined_names_, kFilterDatabaseName, scope);
  if (index != defined_names_.size()) {
    defined_names_.edit([&](std::vector<DefinedName>& entries) {
      entries[index].formula = std::move(formula);
      entries[index].hidden = true;
    });
  } else {
    DefinedName entry;
    entry.name = std::string(kFilterDatabaseName);
    entry.formula = std::move(formula);
    entry.local_sheet_id = scope;
    entry.hidden = true;
    defined_names_.append(std::move(entry));
  }
  const eval::RecalcEngine::LockedMutator mutator = engine_->locked_mutator();
  reindex_formulas_referencing_name(sheets_, mutator, *this, kFilterDatabaseName);
  mark_row_visibility_dependents_dirty_locked(sheets_, mutator, defined_names_);
  return Expected<void, Error>::Ok();
}

Expected<void, Error> Workbook::remove_sheet_auto_filter(std::size_t sheet_index) {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  RETURN_IF_ERROR(check_sheet_index(sheet_index, sheets_.size()));
  sheets_[sheet_index].clear_auto_filter_model();
  const eval::RecalcEngine::LockedMutator mutator = engine_->locked_mutator();
  if (erase_filter_database_name(defined_names_, sheet_index)) {
    reindex_formulas_referencing_name(sheets_, mutator, *this, kFilterDatabaseName);
  }
  mark_row_visibility_dependents_dirty_locked(sheets_, mutator, defined_names_);
  return Expected<void, Error>::Ok();
}

Expected<void, Error> Workbook::set_sheet_auto_filter_xml(std::size_t sheet_index, std::string_view xml) {
  if (xml.empty()) {
    return remove_sheet_auto_filter(sheet_index);
  }
  Expected<AutoFilter, Error> parsed = io::parse_auto_filter_xml(xml);
  RETURN_IF_ERROR(io::check_xml_memory());
  if (parsed && validate_auto_filter_entry(parsed.value())) {
    return set_sheet_auto_filter(sheet_index, std::move(parsed.value()));
  }
  AutoFilter opaque = io::auto_filter_from_xml(xml);
  RETURN_IF_ERROR(io::check_xml_memory());
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  RETURN_IF_ERROR(check_sheet_index(sheet_index, sheets_.size()));
  sheets_[sheet_index].set_auto_filter(std::move(opaque));
  mark_row_visibility_dependents_dirty_locked(sheets_, engine_->locked_mutator(), defined_names_);
  return Expected<void, Error>::Ok();
}

Expected<void, Error> Workbook::set_table_auto_filter(std::size_t table_index, AutoFilter filter) {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  RETURN_IF_ERROR(check_table_index(table_index, tables_.size()));
  RETURN_IF_ERROR(validate_auto_filter_entry(filter));
  tables_[table_index].auto_filter_xml.set(std::move(filter));
  mark_row_visibility_dependents_dirty_locked(sheets_, engine_->locked_mutator(), defined_names_);
  return Expected<void, Error>::Ok();
}

Expected<void, Error> Workbook::remove_table_auto_filter(std::size_t table_index) {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  RETURN_IF_ERROR(check_table_index(table_index, tables_.size()));
  tables_[table_index].auto_filter_xml.reset();
  mark_row_visibility_dependents_dirty_locked(sheets_, engine_->locked_mutator(), defined_names_);
  return Expected<void, Error>::Ok();
}

}  // namespace formulon
