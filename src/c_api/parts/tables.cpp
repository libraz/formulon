//
// C ABI - workbook tables: read-side iteration and create / remove / structure edits; update is in
// `parts/table_update.cpp`.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <tuple>
#include <utility>
#include <vector>

#include "auto_filter.h"
#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "c_api/parts/enum_map.h"
#include "c_api/parts/struct_v1_sizes.h"
#include "c_api/parts/table_style_defaults.h"
#include "c_api/parts/tables_internal.h"
#include "cell.h"
#include "drawing/slicer_edit.h"
#include "eval/text_format/display_text.h"
#include "io/auto_filter_xml.h"
#include "io/xml_escape.h"
#include "io/xml_utils.h"
#include "sheet.h"
#include "sheet_name.h"
#include "table.h"
#include "utils/error.h"
#include "utils/formula_text.h"
#include "utils/status_macros.h"
#include "value.h"
#include "workbook.h"

using formulon::c_api::parts::begin_counted_edit;
using formulon::c_api::parts::c_str_or_null;
using formulon::c_api::parts::check_flag;
using formulon::c_api::parts::check_index;
using formulon::c_api::parts::check_patch_op;
using formulon::c_api::parts::check_record_size;
using formulon::c_api::parts::check_sheet;
using formulon::c_api::parts::check_sheet_rect;
using formulon::c_api::parts::check_tristate;
using formulon::c_api::parts::check_utf8;
using formulon::c_api::parts::check_wb_pointers;
using formulon::c_api::parts::clear_last_error;
using formulon::c_api::parts::display_formula_text;
using formulon::c_api::parts::element_path;
using formulon::c_api::parts::empty_field;
using formulon::c_api::parts::finish_counted_edit;
using formulon::c_api::parts::finish_status;
using formulon::c_api::parts::fresh_read_scratch;
using formulon::c_api::parts::invalid_argument;
using formulon::c_api::parts::invalid_argument_at;
using formulon::c_api::parts::kTotalsRowFunctionTokens;
using formulon::c_api::parts::local_table_index;
using formulon::c_api::parts::not_found;
using formulon::c_api::parts::null_argument;
using formulon::c_api::parts::null_field;
using formulon::c_api::parts::ordinal_of;
using formulon::c_api::parts::publish_scratch;
using formulon::c_api::parts::quoted_context;
using formulon::c_api::parts::reset_record;
using formulon::c_api::parts::resolve_sheet_table;
using formulon::c_api::parts::set_last_error;
using formulon::c_api::parts::SheetUse;
using formulon::c_api::parts::store_cstr;
using formulon::c_api::parts::table_ref_text;
using formulon::c_api::parts::text_or_empty;
using formulon::c_api::parts::TextStore;
using formulon::c_api::parts::to_cell_rect;
using formulon::c_api::parts::to_merge_range;
using formulon::c_api::parts::with_formula_prefix;

namespace formulon {
namespace c_api {
namespace parts {

/// The A1 `ref` of a table covering `rect`, which must be ordered and inside the grid. `path` is the rect's C path.
fm_status_t table_ref_text(const fm_cell_rect_t& rect, const std::string& path, std::string* out) {
  if (auto rc = check_sheet_rect(rect, path); rc != 0) {
    return rc;
  }
  out->clear();
  formulon::append_a1_rectangle(*out, to_merge_range(rect));
  return 0;
}

}  // namespace parts
}  // namespace c_api
}  // namespace formulon

namespace {

/// Style of a newly styled table: the named style with row stripes on, the
/// toggles the desktop application starts a table with.
formulon::TableStyleInfo default_style_info(std::string_view style_name) {
  formulon::TableStyleInfo info;
  if (!style_name.empty()) {
    info.present = true;
    info.name = std::string(style_name);
    info.show_row_stripes = true;
  }
  return info;
}

/// Column names of a new table over `rect`. Without `column_names` each name is
/// its header cell's displayed text, empty for a blank header (every column of
/// a table without a header row), which `Workbook::add_table` then names. With
/// them, a non-blank header cell must already read as its column's name.
/// `*blank` marks the header cells the names are to be written into.
fm_status_t table_column_names(const formulon::Workbook& book, std::size_t sheet_index, const fm_cell_rect_t& rect,
                               bool header_row, const char* const* column_names, const std::string& path,
                               std::size_t column_count, std::vector<std::string>* names, std::vector<bool>* blank) {
  const std::size_t width = static_cast<std::size_t>(rect.last_col - rect.first_col) + 1U;
  if (column_names != nullptr) {
    names->reserve(column_count);
    for (std::size_t i = 0; i < column_count; ++i) {
      names->push_back(text_or_empty(column_names[i]));
    }
  } else {
    names->assign(width, std::string());
  }
  blank->assign(names->size(), false);
  if (header_row) {
    const formulon::Sheet& sheet = book.sheet(sheet_index);
    for (std::size_t i = 0; i < names->size() && i < width; ++i) {
      std::string header = formulon::text_format::format_cell_for_display(
                               book, sheet, rect.first_row, rect.first_col + static_cast<std::uint32_t>(i))
                               .text;
      if (header.empty()) {
        (*blank)[i] = true;
      } else if (column_names == nullptr) {
        (*names)[i] = std::move(header);
      } else if ((*names)[i] != header) {
        const std::string at = element_path(path, i);
        return invalid_argument_at(at, " must match its header cell",
                                   quoted_context(at, (*names)[i]) + " " + quoted_context("header", header));
      }
    }
  }
  return 0;
}

/// Whether a header cell of a new table over `rect` holds a formula.
bool has_header_formula(const formulon::Workbook& book, std::size_t sheet_index, const fm_cell_rect_t& rect) {
  const formulon::Sheet& sheet = book.sheet(sheet_index);
  for (std::uint32_t col = rect.first_col; col <= rect.last_col; ++col) {
    const formulon::Cell* cell = sheet.cell_at(rect.first_row, col);
    if (cell != nullptr && !cell->formula_text.empty()) {
      return true;
    }
  }
  return false;
}

/// Marks in `*rewrite` each header cell of a new table over `rect` holding a formula or non-text constant; once the
/// table exists it takes its column's name as a text cell, keeping its number format, as Excel does.
void mark_header_values(const formulon::Workbook& book, std::size_t sheet_index, const fm_cell_rect_t& rect,
                        std::vector<bool>* rewrite) {
  const formulon::Sheet& sheet = book.sheet(sheet_index);
  for (std::size_t i = 0; i < rewrite->size(); ++i) {
    const formulon::Cell* cell = sheet.cell_at(rect.first_row, rect.first_col + static_cast<std::uint32_t>(i));
    if (cell != nullptr &&
        (!cell->formula_text.empty() || (!cell->cached_value.is_blank() && !cell->cached_value.is_text()))) {
      (*rewrite)[i] = true;
    }
  }
}

}  // namespace

extern "C" fm_status_t fm_sheet_get_table_count(const fm_workbook_t* wb, size_t sheet_index, size_t* out_count) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_count}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  *out_count = static_cast<std::size_t>(
      std::count_if(wb->workbook().tables().begin(), wb->workbook().tables().end(),
                    [sheet_index](const formulon::TableMetadata& table) { return table.sheet_index == sheet_index; }));
  return 0;
}

extern "C" fm_status_t fm_sheet_get_table_at(const fm_workbook_t* wb, size_t sheet_index, size_t table_index,
                                             fm_table_info_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*out); rc != 0) {
    return rc;
  }
  std::size_t index = 0;
  if (auto rc = resolve_sheet_table(wb, sheet_index, table_index, &index); rc != 0) {
    return rc;
  }
  const formulon::TableMetadata& table = wb->workbook().tables()[index];
  const std::optional<formulon::MergeRange> rect = formulon::parse_a1_rectangle(table.ref);
  if (!rect) {
    return invalid_argument("The table ref is not a range", "ref=" + table.ref);
  }
  const formulon::TableStyleInfo& style = table.style_info;
  reset_record(out);
  out->name = table.display_name.c_str();
  out->range = to_cell_rect(*rect);
  out->style_name = style.present && !style.name.empty() ? style.name.c_str() : nullptr;
  out->show_first_column = style.present && style.show_first_column ? 1 : 0;
  out->show_last_column = style.present && style.show_last_column ? 1 : 0;
  out->show_row_stripes = style.present && style.show_row_stripes ? 1 : 0;
  out->show_column_stripes = style.present && style.show_column_stripes ? 1 : 0;
  out->header_row_count = table.header_row ? 1U : 0U;
  out->totals_row_count = table.totals_row ? 1U : 0U;
  out->column_count = static_cast<uint32_t>(table.columns.size());
  return 0;
}

extern "C" fm_status_t fm_workbook_get_table_index(const fm_workbook_t* wb, const char* name, int32_t* out_present,
                                                   size_t* out_sheet_index, size_t* out_table_index) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_present, out_sheet_index, out_table_index}); rc != 0) {
    return rc;
  }
  *out_present = 0;
  *out_sheet_index = 0;
  *out_table_index = 0;
  if (name == nullptr) {
    return null_argument("name");
  }
  if (auto rc = check_utf8({name}); rc != 0) {
    return rc;
  }
  const auto& tables = wb->workbook().tables();
  const std::size_t i = formulon::sheet_names::resolve_table(tables, name);
  if (i != formulon::sheet_names::kNotFound) {
    *out_sheet_index = tables[i].sheet_index;
    *out_table_index = local_table_index(wb->workbook(), i);
    *out_present = 1;
  }
  return 0;
}

extern "C" fm_status_t fm_sheet_get_table_runtime_id(const fm_workbook_t* wb, size_t sheet_index, size_t table_index,
                                                     uint32_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out}); rc != 0) {
    return rc;
  }
  std::size_t global = 0;
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  if (auto rc = resolve_sheet_table(wb, sheet_index, table_index, &global); rc != 0) {
    return rc;
  }
  formulon::RuntimeId& id = wb->workbook().tables()[global].runtime_id;
  if (id.value() == 0U) {
    id.assign(wb->workbook().allocate_runtime_id());
  }
  *out = id.value();
  return 0;
}

extern "C" fm_status_t fm_workbook_resolve_table_runtime_id(const fm_workbook_t* wb, uint32_t id,
                                                            size_t* out_sheet_index, size_t* out_table_index) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_sheet_index, out_table_index}); rc != 0) {
    return rc;
  }
  const auto& tables = wb->workbook().tables();
  // Zero is the id of a table nobody has asked about, so it names none.
  for (std::size_t i = 0; id != 0U && i < tables.size(); ++i) {
    if (tables[i].runtime_id.value() == id) {
      *out_sheet_index = tables[i].sheet_index;
      *out_table_index = local_table_index(wb->workbook(), i);
      return 0;
    }
  }
  return not_found(("id " + std::to_string(id) + " names no table").c_str(), "id=" + std::to_string(id));
}

static fm_status_t apply_add_table(formulon::Workbook& book, size_t sheet_index, const fm_table_spec_t* spec,
                                   const std::string& ref, std::vector<std::string> names,
                                   std::vector<bool> blank_headers, bool recheck, size_t* out_table_index) {
  const fm_cell_rect_t& rect = spec->range;
  const bool header_row = spec->header_row != FM_TRISTATE_FALSE;
  const bool styled = spec->styled != FM_TRISTATE_FALSE;
  if (recheck) {
    names.clear();
    if (auto rc = table_column_names(book, sheet_index, rect, header_row, spec->column_names, "spec.column_names",
                                     spec->column_count, &names, &blank_headers);
        rc != 0) {
      return rc;
    }
  }
  // Header cells are only written once `add_table` has accepted the range, so a refusal leaves them as they were.
  std::vector<bool> rewrite_headers = std::move(blank_headers);
  if (header_row) {
    mark_header_values(book, sheet_index, rect, &rewrite_headers);
  }
  formulon::TableMetadata table;
  table.sheet_index = sheet_index;
  table.name = spec->name;
  table.display_name = spec->name;
  table.ref = ref;
  table.header_row = header_row;
  table.totals_row = spec->totals_row == FM_TRISTATE_TRUE;
  table.columns.reserve(names.size());
  for (const std::string& column_name : names) {
    formulon::TableColumn column;
    column.name = column_name;
    table.columns.push_back(std::move(column));
  }
  if (styled) {
    table.style_info =
        default_style_info(spec->style_name != nullptr ? std::string_view(spec->style_name)
                                                       : formulon::c_api::parts::default_table_style_name(book));
  }
  const std::pair<int32_t, bool formulon::TableStyleInfo::*> toggles[] = {
      {spec->show_first_column, &formulon::TableStyleInfo::show_first_column},
      {spec->show_last_column, &formulon::TableStyleInfo::show_last_column},
      {spec->show_row_stripes, &formulon::TableStyleInfo::show_row_stripes},
      {spec->show_column_stripes, &formulon::TableStyleInfo::show_column_stripes}};
  for (const auto& [value, member] : toggles) {
    if (value == FM_TRISTATE_DEFAULT) {
      continue;
    }
    // A stated toggle on an unstyled table creates the element, as the style-options patch does.
    if (!table.style_info.present) {
      table.style_info.present = true;
      table.style_info.show_row_stripes = true;
    }
    table.style_info.*member = value == FM_TRISTATE_TRUE;
  }
  auto added = book.add_table(std::move(table));
  if (!added) {
    return formulon::c_api::parts::set_last_error(added.error());
  }
  for (std::size_t i = 0; i < rewrite_headers.size(); ++i) {
    if (!rewrite_headers[i]) {
      continue;
    }
    const std::string& name = book.tables()[added.value()].columns[i].name;
    if (auto rc = finish_status(
            book.set_cell_text(sheet_index, rect.first_row, rect.first_col + static_cast<std::uint32_t>(i), name));
        rc != 0) {
      return rc;
    }
  }
  *out_table_index = local_table_index(book, added.value());
  return 0;
}

extern "C" fm_status_t fm_sheet_add_table(fm_workbook_t* wb, size_t sheet_index, const fm_table_spec_t* spec,
                                          size_t* out_table_index) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {spec, out_table_index}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*spec); rc != 0) {
    return rc;
  }
  if (spec->name == nullptr) {
    return null_field("spec.name");
  }
  if (spec->name[0] == '\0') {
    return empty_field("spec.name");
  }
  const fm_cell_rect_t& rect = spec->range;
  std::string ref;
  if (auto rc = table_ref_text(rect, "spec.range", &ref); rc != 0) {
    return rc;
  }
  if (auto rc = check_utf8({spec->name, spec->style_name}); rc != 0) {
    return rc;
  }
  const char* const* column_names = spec->column_names;
  for (size_t i = 0; column_names != nullptr && i < spec->column_count; ++i) {
    if (column_names[i] == nullptr) {
      continue;
    }
    if (column_names[i][0] == '\0') {
      const std::string at = element_path("spec.column_names", i);
      return invalid_argument_at(at, " must not be empty", at + "=");
    }
    if (auto rc = check_utf8(column_names[i], "field", element_path("spec.column_names", i)); rc != 0) {
      return rc;
    }
  }
  for (const auto& [value, field] : {std::pair<int32_t, const char*>{spec->styled, "spec.styled"},
                                     {spec->header_row, "spec.header_row"},
                                     {spec->totals_row, "spec.totals_row"},
                                     {spec->show_first_column, "spec.show_first_column"},
                                     {spec->show_last_column, "spec.show_last_column"},
                                     {spec->show_row_stripes, "spec.show_row_stripes"},
                                     {spec->show_column_stripes, "spec.show_column_stripes"}}) {
    if (auto rc = check_tristate(value, field); rc != 0) {
      return rc;
    }
  }
  if (spec->style_name != nullptr && spec->style_name[0] == '\0') {
    return invalid_argument("spec.style_name must not be empty", "spec.style_name=");
  }
  const bool styled = spec->styled != FM_TRISTATE_FALSE;
  if (!styled && spec->style_name != nullptr) {
    return invalid_argument("spec.style_name must be NULL when spec.styled is false", "spec.styled=false");
  }
  formulon::Workbook& book = wb->workbook();
  if (styled && spec->style_name != nullptr) {
    if (auto rc =
            finish_status(book.check_style_kind(spec->style_name, formulon::StyleKind::kTable, "spec.style_name"));
        rc != 0) {
      return rc;
    }
  }
  const bool header_row = spec->header_row != FM_TRISTATE_FALSE;
  std::vector<std::string> names;
  std::vector<bool> blank_headers;
  if (auto rc = table_column_names(book, sheet_index, rect, header_row, column_names, "spec.column_names",
                                   spec->column_count, &names, &blank_headers);
      rc != 0) {
    return rc;
  }
  // The workbook default is state, not an argument: it is checked after every argument and before any write.
  if (styled && spec->style_name == nullptr) {
    if (auto rc = formulon::c_api::parts::check_default_style_kind(book, formulon::StyleKind::kTable); rc != 0) {
      return rc;
    }
  }
  std::optional<std::string_view> style_name;
  if (styled) {
    style_name = spec->style_name != nullptr ? std::string_view(spec->style_name)
                                             : formulon::c_api::parts::default_table_style_name(book);
  }
  if (const auto checked =
          book.check_add_table(sheet_index, ref, to_merge_range(rect), spec->name, spec->name, names.size(), header_row,
                               spec->totals_row == FM_TRISTATE_TRUE, style_name);
      !checked.has_value()) {
    return finish_status(checked);
  }
  const bool recheck = book.calc_mode() != formulon::CalcMode::kManual;
  // A header formula's value names its column, so pending cells are computed first.
  const formulon::EditSettle settle = header_row && has_header_formula(book, sheet_index, rect)
                                          ? formulon::EditSettle::kBeforeClosing
                                          : formulon::EditSettle::kWhenCounting;
  if (const fm_status_t gate = begin_counted_edit(wb, settle); gate != 0) {
    return gate;
  }
  const fm_status_t applied = apply_add_table(book, sheet_index, spec, ref, std::move(names), std::move(blank_headers),
                                              recheck, out_table_index);
  return finish_counted_edit(wb, applied, {1U, false});
}

static fm_status_t apply_remove_table(fm_workbook_t* wb, std::size_t index) {
  auto& tables = wb->workbook().mutable_tables();
  // Capture identity before erasing: a formula naming the removed table now
  // resolves to nothing (Excel surfaces #NAME? / #REF! at the structured
  // reference), so it needs the same scoped reindex a table create/update
  // triggers, using the name it can no longer find.
  const std::string removed_name = tables[index].name;
  const std::string removed_display_name = tables[index].display_name;
  formulon::remove_table_slicers(wb->workbook(), tables[index].id);
  tables.erase(tables.begin() + static_cast<std::ptrdiff_t>(index));
  wb->workbook().reindex_formulas_for_table_change({removed_name, removed_display_name});
  // The removed table's AutoFilter may have been the sheet's only one with
  // criteria.
  wb->workbook().mark_row_visibility_dependents_dirty();
  return 0;
}

extern "C" fm_status_t fm_sheet_remove_table(fm_workbook_t* wb, size_t sheet_index, size_t table_index) {
  clear_last_error();
  if (wb == nullptr) {
    return null_argument("wb");
  }
  std::size_t index = 0;
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = resolve_sheet_table(wb, sheet_index, table_index, &index); rc != 0) {
    return rc;
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied = apply_remove_table(wb, index);
  return finish_counted_edit(wb, applied, {1U, false});
}

extern "C" fm_status_t fm_sheet_get_table_column_index(const fm_workbook_t* wb, size_t sheet_index, size_t table_index,
                                                       const char* name, int32_t* out_present,
                                                       size_t* out_column_index) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_present, out_column_index}); rc != 0) {
    return rc;
  }
  *out_present = 0;
  *out_column_index = 0;
  if (name == nullptr) {
    return null_argument("name");
  }
  std::size_t index = 0;
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  if (auto rc = resolve_sheet_table(wb, sheet_index, table_index, &index); rc != 0) {
    return rc;
  }
  if (auto rc = check_utf8({name}); rc != 0) {
    return rc;
  }
  const std::size_t found = formulon::sheet_names::resolve_named(wb->workbook().tables()[index].columns, name);
  if (found != formulon::sheet_names::kNotFound) {
    *out_present = 1;
    *out_column_index = found;
  }
  return 0;
}

extern "C" fm_status_t fm_sheet_get_table_column_at(const fm_workbook_t* wb, size_t sheet_index, size_t table_index,
                                                    size_t column_index, fm_table_column_info_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*out); rc != 0) {
    return rc;
  }
  std::size_t index = 0;
  if (auto rc = resolve_sheet_table(wb, sheet_index, table_index, &index); rc != 0) {
    return rc;
  }
  const auto& tables = wb->workbook().tables();
  const auto& columns = tables[index].columns;
  if (auto rc = check_index(column_index, columns.size(), "column_index"); rc != 0) {
    return rc;
  }
  const formulon::TableColumn& col = columns[column_index];
  out->name = col.name.c_str();
  out->totals_row_function =
      ordinal_of(kTotalsRowFunctionTokens, col.totals_function, FM_TABLE_TOTALS_ROW_FUNCTION_NONE);
  out->totals_row_label = c_str_or_null(col.totals_label);
  // Both formulas are shown from inside the table: the totals formula as in its totals row, the calculated-column
  // formula as in the column's first data row.
  TextStore& scratch = fresh_read_scratch(wb);
  const std::string& own_table = tables[index].display_name;
  out->totals_row_formula =
      col.totals_row_formula.empty()
          ? nullptr
          : store_cstr(scratch,
                       with_formula_prefix(display_formula_text(wb->workbook(), col.totals_row_formula, own_table)));
  out->calculated_formula = col.calculated_column_formula.empty()
                                ? nullptr
                                : store_cstr(scratch, with_formula_prefix(display_formula_text(
                                                          wb->workbook(), col.calculated_column_formula, own_table)));
  return 0;
}

extern "C" fm_status_t fm_sheet_get_table_style_options(const fm_workbook_t* wb, size_t sheet_index, size_t table_index,
                                                        int32_t* out_present, fm_table_style_options_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_present, out}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*out); rc != 0) {
    return rc;
  }
  std::size_t index = 0;
  if (auto rc = resolve_sheet_table(wb, sheet_index, table_index, &index); rc != 0) {
    return rc;
  }
  const formulon::TableStyleInfo& style = wb->workbook().tables()[index].style_info;
  reset_record(out);
  out->style_name = c_str_or_null(style.name);
  *out_present = style.present ? 1 : 0;
  out->show_first_column = style.present && style.show_first_column ? 1 : 0;
  out->show_last_column = style.present && style.show_last_column ? 1 : 0;
  out->show_row_stripes = style.present && style.show_row_stripes ? 1 : 0;
  out->show_column_stripes = style.present && style.show_column_stripes ? 1 : 0;
  return 0;
}

namespace {

/// Checks one toggle of a table-style patch: a known op, no `CLEAR`, a 0 / 1 value under `SET`.
fm_status_t check_toggle_patch(fm_patch_op_t op, int32_t value, const char* field) {
  if (auto rc = check_patch_op(op, field, false); rc != 0) {
    return rc;
  }
  if (op == FM_PATCH_OP_SET) {
    return check_flag(value, field);
  }
  return 0;
}

}  // namespace

extern "C" fm_status_t fm_sheet_update_table_style_options(fm_workbook_t* wb, size_t sheet_index, size_t table_index,
                                                           const fm_table_style_options_patch_t* patch) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {patch}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*patch); rc != 0) {
    return rc;
  }
  std::size_t index = 0;
  if (auto rc = resolve_sheet_table(wb, sheet_index, table_index, &index); rc != 0) {
    return rc;
  }
  // The whole patch is checked before anything changes.
  if (auto rc = check_patch_op(patch->style_name_op, "style_name", true); rc != 0) {
    return rc;
  }
  if (patch->style_name_op == FM_PATCH_OP_SET) {
    if (patch->style_name == nullptr) {
      return null_field("style_name");
    }
    if (patch->style_name[0] == '\0') {
      return invalid_argument("style_name must not be empty", "style_name=");
    }
    if (auto rc = check_utf8({patch->style_name}); rc != 0) {
      return rc;
    }
  }
  for (const auto& [op, value, field] :
       {std::tuple<fm_patch_op_t, int32_t, const char*>{patch->show_first_column_op, patch->show_first_column,
                                                        "show_first_column"},
        {patch->show_last_column_op, patch->show_last_column, "show_last_column"},
        {patch->show_row_stripes_op, patch->show_row_stripes, "show_row_stripes"},
        {patch->show_column_stripes_op, patch->show_column_stripes, "show_column_stripes"}}) {
    if (auto rc = check_toggle_patch(op, value, field); rc != 0) {
      return rc;
    }
  }
  if (patch->style_name_op == FM_PATCH_OP_SET) {
    if (auto rc = finish_status(wb->workbook().check_style_kind(patch->style_name, formulon::StyleKind::kTable));
        rc != 0) {
      return rc;
    }
  }
  if (patch->style_name_op == FM_PATCH_OP_KEEP && patch->show_first_column_op == FM_PATCH_OP_KEEP &&
      patch->show_last_column_op == FM_PATCH_OP_KEEP && patch->show_row_stripes_op == FM_PATCH_OP_KEEP &&
      patch->show_column_stripes_op == FM_PATCH_OP_KEEP) {
    return 0;
  }
  formulon::TableStyleInfo& style = wb->workbook().mutable_tables()[index].style_info;
  if (!style.present) {
    style = default_style_info("");
    style.present = true;
    style.show_row_stripes = true;
  }
  if (patch->style_name_op == FM_PATCH_OP_SET) {
    style.name = patch->style_name;
  } else if (patch->style_name_op == FM_PATCH_OP_CLEAR) {
    style.name.clear();
  }
  if (patch->show_first_column_op == FM_PATCH_OP_SET) {
    style.show_first_column = patch->show_first_column != 0;
  }
  if (patch->show_last_column_op == FM_PATCH_OP_SET) {
    style.show_last_column = patch->show_last_column != 0;
  }
  if (patch->show_row_stripes_op == FM_PATCH_OP_SET) {
    style.show_row_stripes = patch->show_row_stripes != 0;
  }
  if (patch->show_column_stripes_op == FM_PATCH_OP_SET) {
    style.show_column_stripes = patch->show_column_stripes != 0;
  }
  return 0;
}

extern "C" fm_status_t fm_sheet_rename_table(fm_workbook_t* wb, size_t sheet_index, size_t table_index,
                                             const char* name) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {name}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_utf8({name}); rc != 0) {
    return rc;
  }
  std::size_t index = 0;
  if (auto rc = resolve_sheet_table(wb, sheet_index, table_index, &index); rc != 0) {
    return rc;
  }
  formulon::Workbook& book = wb->workbook();
  const std::string next_name = name;
  return finish_status(book.rename_table(index, next_name, next_name));
}

static fm_status_t apply_rename_table_column(formulon::Workbook& book, fm_workbook_t* wb, std::size_t index,
                                             size_t column_index, const char* name, const char** out_name) {
  ASSIGN_OR_RETURN_WITH(auto renamed, book.rename_table_column(index, column_index, name), set_last_error);
  *out_name = publish_scratch(wb, std::move(renamed));
  return 0;
}

extern "C" fm_status_t fm_sheet_rename_table_column(fm_workbook_t* wb, size_t sheet_index, size_t table_index,
                                                    size_t column_index, const char* name, const char** out_name) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {name, out_name}); rc != 0) {
    return rc;
  }
  formulon::Workbook& book = wb->workbook();
  std::size_t index = 0;
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = resolve_sheet_table(wb, sheet_index, table_index, &index); rc != 0) {
    return rc;
  }
  if (auto rc = check_index(column_index, book.tables()[index].columns.size(), "column_index"); rc != 0) {
    return rc;
  }
  if (auto rc = check_utf8({name}); rc != 0) {
    return rc;
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied = apply_rename_table_column(book, wb, index, column_index, name, out_name);
  return finish_counted_edit(wb, applied, {1U, false});
}

static fm_status_t apply_insert_table_rows(fm_workbook_t* wb, size_t sheet_index, std::size_t index, uint32_t first,
                                           uint32_t last) {
  return finish_status(wb->workbook().insert_table_rows(sheet_index, index, first, last));
}

extern "C" fm_status_t fm_sheet_insert_table_rows(fm_workbook_t* wb, size_t sheet_index, size_t table_index,
                                                  uint32_t first, uint32_t last) {
  clear_last_error();
  if (wb == nullptr) {
    return null_argument("wb");
  }
  std::size_t index = 0;
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = resolve_sheet_table(wb, sheet_index, table_index, &index); rc != 0) {
    return rc;
  }
  if (auto rc = finish_status(wb->workbook().check_table_insert_span(sheet_index, index, first, last, true)); rc != 0) {
    return rc;
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied = apply_insert_table_rows(wb, sheet_index, index, first, last);
  return finish_counted_edit(wb, applied, {1U, false});
}

static fm_status_t apply_insert_table_columns(fm_workbook_t* wb, size_t sheet_index, std::size_t index, uint32_t first,
                                              uint32_t last) {
  return finish_status(wb->workbook().insert_table_columns(sheet_index, index, first, last));
}

extern "C" fm_status_t fm_sheet_insert_table_columns(fm_workbook_t* wb, size_t sheet_index, size_t table_index,
                                                     uint32_t first, uint32_t last) {
  clear_last_error();
  if (wb == nullptr) {
    return null_argument("wb");
  }
  std::size_t index = 0;
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = resolve_sheet_table(wb, sheet_index, table_index, &index); rc != 0) {
    return rc;
  }
  if (auto rc = finish_status(wb->workbook().check_table_insert_span(sheet_index, index, first, last, false));
      rc != 0) {
    return rc;
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied = apply_insert_table_columns(wb, sheet_index, index, first, last);
  return finish_counted_edit(wb, applied, {2U, false});
}
