//
// C ABI - What-If data tables: creating, reading and removing them, and the
// explicit table calculation.

#include <cstddef>
#include <cstdint>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "c_api/parts/struct_v1_sizes.h"
#include "eval/function_registry.h"
#include "utils/error.h"
#include "utils/status_macros.h"
#include "workbook.h"

using formulon::c_api::parts::begin_counted_edit;
using formulon::c_api::parts::begin_record;
using formulon::c_api::parts::cell_context;
using formulon::c_api::parts::check_flag;
using formulon::c_api::parts::check_record_size;
using formulon::c_api::parts::check_sheet;
using formulon::c_api::parts::check_sheet_cell;
using formulon::c_api::parts::check_wb_pointers;
using formulon::c_api::parts::clear_last_error;
using formulon::c_api::parts::finish_counted_edit;
using formulon::c_api::parts::finish_status;
using formulon::c_api::parts::not_found;
using formulon::c_api::parts::null_argument;
using formulon::c_api::parts::set_last_error;
using formulon::c_api::parts::SheetUse;
using formulon::c_api::parts::to_cell_rect;

namespace {

formulon::DataTableInput input_of(int32_t has, uint32_t row, uint32_t col) {
  formulon::DataTableInput input;
  input.present = has != 0;
  input.row = row;
  input.col = col;
  return input;
}

}  // namespace

static fm_status_t apply_add_data_table(fm_workbook_t* wb, size_t sheet_index, const formulon::MergeRange& ref,
                                        formulon::DataTableInput row_input, formulon::DataTableInput col_input,
                                        fm_cell_address_t* out_cell) {
  RETURN_IF_ERROR_WITH(wb->workbook().add_data_table(sheet_index, ref, row_input, col_input), set_last_error);
  if (out_cell != nullptr) {
    // The engine stores the range normalised; report its top-left cell.
    const formulon::DataTable* table = wb->workbook().data_table_at(sheet_index, ref.first_row, ref.first_col);
    *out_cell = fm_cell_address_t{table->ref.first_row, table->ref.first_col};
  }
  return 0;
}

extern "C" fm_status_t fm_sheet_add_data_table(fm_workbook_t* wb, size_t sheet_index, const fm_data_table_t* spec,
                                               fm_cell_address_t* out_cell) {
  clear_last_error();
  if (out_cell != nullptr) {
    *out_cell = fm_cell_address_t{};
  }
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (spec == nullptr) {
    return null_argument("spec");
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*spec); rc != 0) {
    return rc;
  }
  if (auto rc = check_flag(spec->has_row_input, "spec.has_row_input"); rc != 0) {
    return rc;
  }
  if (auto rc = check_flag(spec->has_column_input, "spec.has_column_input"); rc != 0) {
    return rc;
  }
  const auto ref =
      formulon::normalized({spec->rect.first_row, spec->rect.first_col, spec->rect.last_row, spec->rect.last_col});
  const auto row_input = input_of(spec->has_row_input, spec->row_input_row, spec->row_input_col);
  const auto col_input = input_of(spec->has_column_input, spec->column_input_row, spec->column_input_col);
  if (auto rc = finish_status(wb->workbook().check_add_data_table(sheet_index, ref, row_input, col_input)); rc != 0) {
    return rc;
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied = apply_add_data_table(wb, sheet_index, ref, row_input, col_input, out_cell);
  return finish_counted_edit(wb, applied, {1U, false});
}

extern "C" fm_status_t fm_sheet_get_data_table(const fm_workbook_t* wb, size_t sheet_index, uint32_t row, uint32_t col,
                                               int32_t* out_present, fm_data_table_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_present, out}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet_cell(wb, sheet_index, SheetUse::kWorksheet, row, col); rc != 0) {
    return rc;
  }
  if (auto rc = begin_record(out); rc != 0) {
    return rc;
  }
  *out_present = 0;
  const formulon::DataTable* table = wb->workbook().data_table_at(sheet_index, row, col);
  if (table == nullptr) {
    return 0;
  }
  const formulon::DataTableInput row_in = table->row_input();
  const formulon::DataTableInput col_in = table->col_input();
  *out_present = 1;
  out->rect = to_cell_rect(table->ref);
  out->has_row_input = row_in.present ? 1 : 0;
  out->has_column_input = col_in.present ? 1 : 0;
  out->row_input_row = row_in.row;
  out->row_input_col = row_in.col;
  out->column_input_row = col_in.row;
  out->column_input_col = col_in.col;
  out->two_dimensional = table->two_dimensional ? 1 : 0;
  out->row_oriented = table->row_oriented ? 1 : 0;
  out->row_input_deleted = row_in.deleted ? 1 : 0;
  out->column_input_deleted = col_in.deleted ? 1 : 0;
  return 0;
}

static fm_status_t apply_remove_data_table(fm_workbook_t* wb, size_t sheet_index, uint32_t row, uint32_t col) {
  return finish_status(wb->workbook().remove_data_table(sheet_index, row, col));
}

extern "C" fm_status_t fm_sheet_remove_data_table(fm_workbook_t* wb, size_t sheet_index, uint32_t row, uint32_t col) {
  clear_last_error();
  if (auto rc = check_sheet_cell(wb, sheet_index, SheetUse::kWorksheet, row, col); rc != 0) {
    return rc;
  }
  if (wb->workbook().data_table_at(sheet_index, row, col) == nullptr) {
    return not_found("no data table at that cell", cell_context(row, col));
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied = apply_remove_data_table(wb, sheet_index, row, col);
  return finish_counted_edit(wb, applied, {1U, false});
}

extern "C" fm_status_t fm_workbook_recalc_data_tables(fm_workbook_t* wb) {
  clear_last_error();
  if (wb == nullptr) {
    return null_argument("wb");
  }
  return finish_status(wb->workbook().recalc_data_tables(formulon::eval::default_registry()));
}
