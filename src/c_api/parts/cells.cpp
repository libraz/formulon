//
// C ABI - cell mutation (set_*), cell read (get_value, lambda_text_at),
// flat-enumeration (cell_count, cell_at), and dynamic-array spill info.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <iterator>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "auto_filter.h"
#include "c_api/formulon_c.h"
#include "c_api/parts/cell_range.h"
#include "c_api/parts/common.h"
#include "c_api/parts/enum_map.h"
#include "c_api/parts/pivot_internal.h"
#include "c_api/parts/struct_v1_sizes.h"
#include "c_api/parts/styles_records.h"
#include "cell.h"
#include "eval/entry_format.h"
#include "eval/eval_profile_scope.h"
#include "eval/lambda_format.h"
#include "eval/lambda_value.h"
#include "eval/text_format/number_format.h"
#include "parser/ast_format_r1c1.h"
#include "parser/parser.h"
#include "phonetic.h"
#include "pivot/pivot_source.h"
#include "sheet.h"
#include "sheet_name.h"
#include "style_resolve.h"
#include "styles.h"
#include "table.h"
#include "utils/arena.h"
#include "utils/double_format.h"
#include "utils/error.h"
#include "utils/formula_text.h"
#include "utils/resource_budget.h"
#include "utils/status_macros.h"
#include "utils/subnormal_flush.h"
#include "value.h"
#include "workbook.h"

using formulon::c_api::parts::array_member;
using formulon::c_api::parts::begin_record;
using formulon::c_api::parts::cell_rect_from_extent;
using formulon::c_api::parts::check_cell_coord;
using formulon::c_api::parts::check_cell_text_length;
using formulon::c_api::parts::check_entered_cell_formula;
using formulon::c_api::parts::check_finite;
using formulon::c_api::parts::check_index;
using formulon::c_api::parts::check_record_size;
using formulon::c_api::parts::check_sheet;
using formulon::c_api::parts::check_sheet_cell;
using formulon::c_api::parts::check_sheet_index;
using formulon::c_api::parts::check_sheet_rect;
using formulon::c_api::parts::check_utf8;
using formulon::c_api::parts::clear_last_error;
using formulon::c_api::parts::display_formula;
using formulon::c_api::parts::display_formula_text;
using formulon::c_api::parts::ensure_calculated;
using formulon::c_api::parts::finish_status;
using formulon::c_api::parts::fresh_read_scratch;
using formulon::c_api::parts::invalid_argument;
using formulon::c_api::parts::invalid_error_code;
using formulon::c_api::parts::is_valid_error_code;
using formulon::c_api::parts::not_found;
using formulon::c_api::parts::note_cell_in_error;
using formulon::c_api::parts::null_argument;
using formulon::c_api::parts::null_field;
using formulon::c_api::parts::pivot_spill_info;
using formulon::c_api::parts::publish_scratch;
using formulon::c_api::parts::reset_record;
using formulon::c_api::parts::set_binding_error;
using formulon::c_api::parts::set_last_error;
using formulon::c_api::parts::SheetUse;
using formulon::c_api::parts::table_display_name_at;
using formulon::c_api::parts::TextStore;
using formulon::c_api::parts::to_c;
using formulon::c_api::parts::value_to_fm;
using formulon::c_api::parts::with_formula_prefix;

// ---------------------------------------------------------------------------
// Cell mutation
// ---------------------------------------------------------------------------

namespace {

// Writes an entry into (`row`, `col`) the way Excel stores one: a cell that
// did not own a style takes its row's style, else its column's.
template <typename Write>
fm_status_t enter_cell(fm_workbook_t* wb, size_t sheet_index, uint32_t row, uint32_t col, Write&& write) {
  formulon::Workbook& book = wb->workbook();
  const formulon::EffectiveXf inherited = formulon::select_effective_xf(book.sheet(sheet_index), row, col);
  RETURN_IF_ERROR_WITH(write(book), set_last_error);
  if (inherited.source == formulon::StyleSource::kRow || inherited.source == formulon::StyleSource::kColumn) {
    RETURN_IF_ERROR_WITH(book.set_cell_xf_index(sheet_index, row, col, inherited.xf_index), set_last_error);
  }
  return 0;
}

// A literal typed through a C setter edits a PivotTable source that holds the cell. The readers write through the
// Workbook setters and leave the flag alone.
void mark_pivot_sources_edited(fm_workbook_t* wb, size_t sheet_index, uint32_t row, uint32_t col) {
  formulon::pivot::mark_sources_edited(wb->workbook(), sheet_index, formulon::MergeRange{row, col, row, col});
}

// Table and column whose header cell is (`row`, `col`).
struct HeaderCell {
  std::size_t table;
  std::size_t column;
};

std::optional<HeaderCell> table_header_cell(const formulon::Workbook& book, size_t sheet_index, uint32_t row,
                                            uint32_t col) {
  const std::optional<std::size_t> table = book.table_containing(sheet_index, row, col);
  if (!table) {
    return std::nullopt;
  }
  const formulon::TableMetadata& meta = book.tables()[*table];
  const std::optional<formulon::MergeRange> rect = formulon::parse_a1_rectangle(meta.ref);
  if (!meta.header_row || !rect || row != rect->first_row) {
    return std::nullopt;
  }
  return HeaderCell{*table, static_cast<std::size_t>(col - rect->first_col)};
}

// After a write to (`row`, `col`) through a C setter: a totals-row cell sets its column's totals settings, and a
// blank data cell drops the calculated-column mark of a column left with no data. The readers write through the
// Workbook setters and keep what the file declares.
fm_status_t follow_table_cell(fm_workbook_t* wb, size_t sheet_index, uint32_t row, uint32_t col, bool blank) {
  formulon::Workbook& book = wb->workbook();
  const std::optional<std::size_t> table = book.table_containing(sheet_index, row, col);
  if (!table) {
    return 0;
  }
  const formulon::TableMetadata& meta = book.tables()[*table];
  const std::optional<formulon::MergeRange> rect = formulon::parse_a1_rectangle(meta.ref);
  if (!rect) {
    return 0;
  }
  const std::size_t column = col - rect->first_col;
  if (meta.totals_row && row == rect->last_row) {
    book.sync_table_totals_cell(*table, column);
    return 0;
  }
  const std::uint32_t first_data = rect->first_row + (meta.header_row ? 1U : 0U);
  // A value or formula written into the blank placeholder row of a header-only table makes it a data row.
  if (!blank && meta.insert_row && row >= first_data) {
    book.mutable_tables()[*table].insert_row = false;
  }
  if (blank && row >= first_data) {
    return finish_status(book.drop_calculated_column_if_empty(sheet_index, *table, column));
  }
  return 0;
}

// `follow_table_cell` for every totals-row cell of a multi-cell write over `rect`.
void follow_table_totals_cells(fm_workbook_t* wb, size_t sheet_index, const fm_cell_rect_t& rect) {
  formulon::Workbook& book = wb->workbook();
  for (std::size_t i = 0; i < book.tables().size(); ++i) {
    const formulon::TableMetadata& meta = book.tables()[i];
    const std::optional<formulon::MergeRange> table = formulon::parse_a1_rectangle(meta.ref);
    if (meta.sheet_index != sheet_index || !meta.totals_row || !table || table->last_row < rect.first_row ||
        table->last_row > rect.last_row) {
      continue;
    }
    const std::uint32_t first = std::max(table->first_col, rect.first_col);
    const std::uint32_t last = std::min(table->last_col, rect.last_col);
    for (std::uint32_t col = first; col <= last; ++col) {
      book.sync_table_totals_cell(i, col - table->first_col);
    }
  }
}

// A value entered into a table's header cell renames the column to its text,
// as Excel does; the header cell then holds the final name.
fm_status_t rename_from_header(fm_workbook_t* wb, const HeaderCell& header, std::string_view text) {
  auto renamed = wb->workbook().rename_table_column(header.table, header.column, text);
  return renamed ? 0 : set_last_error(renamed.error());
}

fm_status_t validate_set_number(uint32_t row, uint32_t col, double value) {
  if (auto rc = check_cell_coord(row, col); rc != 0) {
    return rc;
  }
  return check_finite(value, "value");
}

fm_status_t validate_set_bool(uint32_t row, uint32_t col) {
  return check_cell_coord(row, col);
}

fm_status_t validate_set_error(uint32_t row, uint32_t col, int32_t error) {
  if (auto rc = check_cell_coord(row, col); rc != 0) {
    return rc;
  }
  if (!is_valid_error_code(error)) {
    return invalid_error_code(error);
  }
  return 0;
}

fm_status_t validate_set_text(uint32_t row, uint32_t col, const char* utf8) {
  if (utf8 == nullptr) {
    return null_argument("utf8");
  }
  if (auto rc = check_cell_coord(row, col); rc != 0) {
    return rc;
  }
  if (auto rc = check_utf8({utf8}); rc != 0) {
    return rc;
  }
  return check_cell_text_length(utf8, "text");
}

fm_status_t validate_set_blank(uint32_t row, uint32_t col) {
  return check_cell_coord(row, col);
}

// Check part of `fm_sheet_set_value` for (`row`, `col`): writes nothing.
fm_status_t check_set_value(uint32_t row, uint32_t col, const fm_value_t* value) {
  switch (value->kind) {
    case FM_VALUE_KIND_BLANK:
      return validate_set_blank(row, col);
    case FM_VALUE_KIND_NUMBER:
      return validate_set_number(row, col, value->u.number);
    case FM_VALUE_KIND_BOOL:
      return validate_set_bool(row, col);
    case FM_VALUE_KIND_TEXT:
      return validate_set_text(row, col, value->u.text);
    case FM_VALUE_KIND_ERROR:
      return validate_set_error(row, col, value->u.error_code);
    case FM_VALUE_KIND_PICTURE:
      return check_cell_coord(row, col);
    default:
      return invalid_argument("value kind is not a literal", "kind=" + std::to_string(value->kind));
  }
}

// Check part of `fm_sheet_set_formula` for a cell that takes the formula as a formula: `*bound` receives the bound
// text and a non-null `parsed` the entry parse.
fm_status_t check_set_formula(const fm_workbook_t* wb, size_t sheet_index, uint32_t row, uint32_t col,
                              const char* formula, std::string* bound, formulon::PreparedFormula* parsed) {
  return check_entered_cell_formula(wb, sheet_index, row, col, formula,
                                    "row=" + std::to_string(row) + " col=" + std::to_string(col), bound, parsed);
}

fm_status_t apply_set_number(fm_workbook_t* wb, size_t sheet_index, uint32_t row, uint32_t col, double value) {
  // Excel stores an entered subnormal as 0.
  value = formulon::flush_subnormal(value);
  if (const auto header = table_header_cell(wb->workbook(), sheet_index, row, col)) {
    std::string text;
    formulon::format_double(text, value);
    return rename_from_header(wb, *header, text);
  }
  if (auto rc = enter_cell(wb, sheet_index, row, col,
                           [&](formulon::Workbook& book) {
                             return book.set_cell_value(sheet_index, row, col, formulon::Value::number(value));
                           });
      rc != 0) {
    return rc;
  }
  mark_pivot_sources_edited(wb, sheet_index, row, col);
  return follow_table_cell(wb, sheet_index, row, col, false);
}

fm_status_t apply_set_bool(fm_workbook_t* wb, size_t sheet_index, uint32_t row, uint32_t col, int32_t value) {
  if (const auto header = table_header_cell(wb->workbook(), sheet_index, row, col)) {
    return rename_from_header(wb, *header, value != 0 ? "TRUE" : "FALSE");
  }
  if (auto rc = enter_cell(wb, sheet_index, row, col,
                           [&](formulon::Workbook& book) {
                             return book.set_cell_value(sheet_index, row, col, formulon::Value::boolean(value != 0));
                           });
      rc != 0) {
    return rc;
  }
  mark_pivot_sources_edited(wb, sheet_index, row, col);
  return follow_table_cell(wb, sheet_index, row, col, false);
}

fm_status_t apply_set_error(fm_workbook_t* wb, size_t sheet_index, uint32_t row, uint32_t col, int32_t error) {
  if (const auto header = table_header_cell(wb->workbook(), sheet_index, row, col)) {
    return rename_from_header(wb, *header, formulon::display_name(static_cast<formulon::ErrorCode>(error)));
  }
  if (auto rc = enter_cell(wb, sheet_index, row, col,
                           [&](formulon::Workbook& book) {
                             return book.set_cell_value(
                                 sheet_index, row, col,
                                 formulon::Value::error(static_cast<formulon::ErrorCode>(error)));
                           });
      rc != 0) {
    return rc;
  }
  mark_pivot_sources_edited(wb, sheet_index, row, col);
  return follow_table_cell(wb, sheet_index, row, col, false);
}

fm_status_t apply_set_text(fm_workbook_t* wb, size_t sheet_index, uint32_t row, uint32_t col, const char* utf8) {
  if (const auto header = table_header_cell(wb->workbook(), sheet_index, row, col)) {
    return rename_from_header(wb, *header, utf8);
  }
  // Copy directly into the destination cell. Keeping every overwritten
  // input in a handle-global deque leaked one string per C-ABI write.
  if (auto rc = enter_cell(wb, sheet_index, row, col,
                           [&](formulon::Workbook& book) { return book.set_cell_text(sheet_index, row, col, utf8); });
      rc != 0) {
    return rc;
  }
  mark_pivot_sources_edited(wb, sheet_index, row, col);
  return follow_table_cell(wb, sheet_index, row, col, false);
}

fm_status_t apply_set_blank(fm_workbook_t* wb, size_t sheet_index, uint32_t row, uint32_t col) {
  if (const auto header = table_header_cell(wb->workbook(), sheet_index, row, col)) {
    return rename_from_header(wb, *header, std::string_view());
  }
  if (auto rc = finish_status(wb->workbook().set_cell_value(sheet_index, row, col, formulon::Value::blank()));
      rc != 0) {
    return rc;
  }
  mark_pivot_sources_edited(wb, sheet_index, row, col);
  return follow_table_cell(wb, sheet_index, row, col, true);
}

fm_status_t apply_set_picture_value(fm_workbook_t* wb, size_t sheet_index, uint32_t row, uint32_t col,
                                    const fm_value_t* value) {
  if (auto rc = enter_cell(wb, sheet_index, row, col,
                           [&](formulon::Workbook& book) {
                             return book.place_picture_value(sheet_index, row, col, value->u.picture_id);
                           });
      rc != 0) {
    return rc;
  }
  mark_pivot_sources_edited(wb, sheet_index, row, col);
  return follow_table_cell(wb, sheet_index, row, col, false);
}

fm_status_t apply_set_value(fm_workbook_t* wb, size_t sheet_index, uint32_t row, uint32_t col,
                            const fm_value_t* value) {
  switch (value->kind) {
    case FM_VALUE_KIND_BLANK:
      return apply_set_blank(wb, sheet_index, row, col);
    case FM_VALUE_KIND_NUMBER:
      return apply_set_number(wb, sheet_index, row, col, value->u.number);
    case FM_VALUE_KIND_BOOL:
      return apply_set_bool(wb, sheet_index, row, col, value->u.boolean);
    case FM_VALUE_KIND_TEXT:
      return apply_set_text(wb, sheet_index, row, col, value->u.text);
    case FM_VALUE_KIND_ERROR:
      return apply_set_error(wb, sheet_index, row, col, value->u.error_code);
    case FM_VALUE_KIND_PICTURE:
      return apply_set_picture_value(wb, sheet_index, row, col, value);
    default:
      return invalid_argument("value kind is not a literal", "kind=" + std::to_string(value->kind));
  }
}

// True when the cell shows a text format (its own, else its row's, else its column's): Excel stores a formula entered
// there as text.
bool shows_text_format(const fm_workbook_t* wb, size_t sheet_index, uint32_t row, uint32_t col) {
  const formulon::Workbook& book = wb->workbook();
  const formulon::StylesTable& styles = book.styles();
  const std::uint32_t shown = formulon::select_effective_xf(book.sheet(sheet_index), row, col).xf_index;
  if (shown >= styles.cell_xfs.size()) {
    return false;
  }
  const std::optional<std::string_view> code = formulon::effective_num_fmt(styles, styles.cell_xfs[shown].num_fmt_id);
  const formulon::eval::ScopedEvalProfile profile_scope(book.excel_profile(), book.text_index_unit());
  return code.has_value() &&
         formulon::text_format::is_text_format(*code, formulon::text_format::FormatDialect::kStored);
}

// The text a formula entered into a text-formatted cell leaves there: the formula with its leading `=`.
std::string entered_formula_text(const char* formula) {
  return formula[0] == '=' ? std::string(formula) : "=" + std::string(formula);
}

// Writes `text` into every cell of `range` as one edit.
fm_status_t set_range_text(fm_workbook_t* wb, size_t sheet_index, const fm_cell_rect_t& range,
                           const std::string& text) {
  if (auto rc = validate_set_text(range.first_row, range.first_col, text.c_str()); rc != 0) {
    return rc;
  }
  // The rectangle refuses what an array formula there would, changing nothing.
  if (auto rc = finish_status(wb->workbook().check_array_formula_target(sheet_index, range.first_row, range.first_col,
                                                                        range.last_row - range.first_row + 1U,
                                                                        range.last_col - range.first_col + 1U));
      rc != 0) {
    return rc;
  }
  // The array setter's gate, so an edit batch refuses the range whatever its format.
  if (fm_status_t gate = formulon::c_api::parts::begin_counted_edit(wb, formulon::EditSettle::kWhenCounting);
      gate != 0) {
    return gate;
  }
  // Row by row, so a block wholly inside the range is cleared through its anchor before its other cells.
  fm_status_t applied = 0;
  for (std::uint32_t r = range.first_row; applied == 0 && r <= range.last_row; ++r) {
    for (std::uint32_t c = range.first_col; applied == 0 && c <= range.last_col; ++c) {
      applied = apply_set_text(wb, sheet_index, r, c, text.c_str());
    }
  }
  return formulon::c_api::parts::finish_counted_edit(wb, applied, formulon::EditPasses{1U, false});
}

// A cell showing General takes the number format `num_fmt_id` an entered formula gives it, keeping the rest of its
// style, as Excel does.
fm_status_t take_entry_number_format(fm_workbook_t* wb, size_t sheet_index, uint32_t row, uint32_t col,
                                     std::uint16_t num_fmt_id) {
  formulon::Workbook& book = wb->workbook();
  formulon::StylesTable& styles = book.mutable_styles();
  const std::uint32_t shown = formulon::select_effective_xf(book.sheet(sheet_index), row, col).xf_index;
  formulon::CellXf xf = shown < styles.cell_xfs.size() ? styles.cell_xfs[shown] : formulon::CellXf{};
  if (xf.num_fmt_id != 0U) {
    return 0;
  }
  formulon::c_api::parts::ensure_default_cell_xf(styles);
  xf.num_fmt_id = num_fmt_id;
  xf.apply_number_format = true;
  RETURN_IF_ERROR_WITH(book.set_cell_xf_index(sheet_index, row, col, formulon::intern_cell_xf(styles, std::move(xf))),
                       set_last_error);
  return 0;
}

// The cells a formula entered at (`row`, `col`) may write: the column's data cells when the cell is a table data
// cell, which a calculated-column fill may take, else the cell alone. A `growth` the entry makes counts as done.
formulon::MergeRange entry_reach(const formulon::Workbook& book, size_t sheet_index, uint32_t row, uint32_t col,
                                 const std::optional<formulon::TableGrowth>& growth = std::nullopt) {
  const formulon::MergeRange cell{row, col, row, col};
  const std::optional<std::size_t> table =
      growth ? std::optional<std::size_t>(growth->table) : book.table_containing(sheet_index, row, col);
  if (!table) {
    return cell;
  }
  const formulon::TableMetadata& meta = book.tables()[*table];
  const std::optional<formulon::MergeRange> rect =
      growth ? std::optional<formulon::MergeRange>(growth->grown) : formulon::parse_a1_rectangle(meta.ref);
  if (!rect) {
    return cell;
  }
  const std::uint32_t first = rect->first_row + (meta.header_row ? 1U : 0U);
  const std::uint32_t last = rect->last_row - (meta.totals_row ? 1U : 0U);
  return row >= first && row <= last ? formulon::MergeRange{first, col, last, col} : cell;
}

// Writes `formula` at (`row`, `col`) as an entry; `*written` receives the formula cells the entry wrote. With `fill`
// off the entry never fills a calculated column.
fm_status_t apply_set_formula(fm_workbook_t* wb, size_t sheet_index, uint32_t row, uint32_t col,
                              formulon::PreparedFormula formula, bool fill, formulon::MergeRange* written) {
  *written = formulon::MergeRange{row, col, row, col};
  // A formula entered into a table's header cell leaves the text 0 there, as Excel does.
  if (const auto header = table_header_cell(wb->workbook(), sheet_index, row, col)) {
    return rename_from_header(wb, *header, "0");
  }
  const std::uint16_t num_fmt_id =
      formula.root == nullptr ? 0U : formulon::eval::entry_number_format(*formula.root, wb->workbook(), sheet_index);
  if (auto rc = enter_cell(
          wb, sheet_index, row, col,
          [&](formulon::Workbook& book) { return book.set_cell_formula(sheet_index, row, col, std::move(formula)); });
      rc != 0) {
    return rc;
  }
  // The cell was just written, so setting its xf cannot fail on its address.
  if (num_fmt_id != 0U) {
    if (auto rc = take_entry_number_format(wb, sheet_index, row, col, num_fmt_id); rc != 0) {
      return rc;
    }
  }
  if (auto rc = follow_table_cell(wb, sheet_index, row, col, false); rc != 0) {
    return rc;
  }
  if (!fill) {
    return 0;
  }
  auto filled = wb->workbook().follow_entered_table_formula(sheet_index, row, col);
  if (!filled) {
    return set_last_error(filled.error());
  }
  *written = filled.value();
  return 0;
}

// Writes `bound` as a legacy array over `range`; a one-cell array then fills its table column as an entry does, and
// `*written` receives the formula cells written.
fm_status_t apply_set_array_formula(fm_workbook_t* wb, std::size_t sheet_index, const fm_cell_rect_t& range,
                                    std::uint32_t rows, std::uint32_t cols, std::string bound,
                                    formulon::MergeRange* written) {
  *written = formulon::MergeRange{range.first_row, range.first_col, range.first_row, range.first_col};
  if (auto rc = enter_cell(wb, sheet_index, range.first_row, range.first_col,
                           [&](formulon::Workbook& book) {
                             return book.set_array_formula(sheet_index, range.first_row, range.first_col, rows, cols,
                                                           std::move(bound));
                           });
      rc != 0) {
    return rc;
  }
  follow_table_totals_cells(wb, sheet_index, range);
  if (rows != 1U || cols != 1U) {
    return 0;
  }
  auto filled = wb->workbook().follow_entered_table_formula(sheet_index, range.first_row, range.first_col);
  if (!filled) {
    return set_last_error(filled.error());
  }
  *written = filled.value();
  return 0;
}

// Grows the table an entry over `rect` extends, as Excel's table AutoExpand does; the edit gate has passed.
void grow_table_for_entry(fm_workbook_t* wb, size_t sheet_index, const formulon::MergeRange& rect) {
  formulon::Workbook& book = wb->workbook();
  if (const std::optional<formulon::TableGrowth> growth = book.plan_table_growth(sheet_index, rect)) {
    book.grow_table(*growth);
  }
}

}  // namespace

extern "C" fm_status_t fm_sheet_set_number(fm_workbook_t* wb, size_t sheet_index, uint32_t row, uint32_t col,
                                           double value) {
  clear_last_error();
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = validate_set_number(row, col, value); rc != 0) {
    return rc;
  }
  if (fm_status_t gate = formulon::c_api::parts::begin_cell_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  grow_table_for_entry(wb, sheet_index, formulon::MergeRange{row, col, row, col});
  const fm_status_t applied = apply_set_number(wb, sheet_index, row, col, value);
  return formulon::c_api::parts::finish_cell_edit(wb, applied, formulon::EditPasses{1U, false});
}

extern "C" fm_status_t fm_sheet_set_bool(fm_workbook_t* wb, size_t sheet_index, uint32_t row, uint32_t col,
                                         int32_t value) {
  clear_last_error();
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = validate_set_bool(row, col); rc != 0) {
    return rc;
  }
  if (fm_status_t gate = formulon::c_api::parts::begin_cell_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  grow_table_for_entry(wb, sheet_index, formulon::MergeRange{row, col, row, col});
  const fm_status_t applied = apply_set_bool(wb, sheet_index, row, col, value);
  return formulon::c_api::parts::finish_cell_edit(wb, applied, formulon::EditPasses{1U, false});
}

extern "C" fm_status_t fm_sheet_set_error(fm_workbook_t* wb, size_t sheet_index, uint32_t row, uint32_t col,
                                          int32_t error) {
  clear_last_error();
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = validate_set_error(row, col, error); rc != 0) {
    return rc;
  }
  if (fm_status_t gate = formulon::c_api::parts::begin_cell_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  grow_table_for_entry(wb, sheet_index, formulon::MergeRange{row, col, row, col});
  const fm_status_t applied = apply_set_error(wb, sheet_index, row, col, error);
  return formulon::c_api::parts::finish_cell_edit(wb, applied, formulon::EditPasses{1U, false});
}

extern "C" fm_status_t fm_sheet_set_text(fm_workbook_t* wb, size_t sheet_index, uint32_t row, uint32_t col,
                                         const char* utf8) {
  clear_last_error();
  if (wb == nullptr) {
    return null_argument("wb");
  }
  if (utf8 == nullptr) {
    return null_argument("utf8");
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = validate_set_text(row, col, utf8); rc != 0) {
    return rc;
  }
  if (fm_status_t gate = formulon::c_api::parts::begin_cell_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  grow_table_for_entry(wb, sheet_index, formulon::MergeRange{row, col, row, col});
  const fm_status_t applied = apply_set_text(wb, sheet_index, row, col, utf8);
  return formulon::c_api::parts::finish_cell_edit(wb, applied, formulon::EditPasses{1U, false});
}

extern "C" fm_status_t fm_sheet_set_blank(fm_workbook_t* wb, size_t sheet_index, uint32_t row, uint32_t col) {
  clear_last_error();
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = validate_set_blank(row, col); rc != 0) {
    return rc;
  }
  if (fm_status_t gate = formulon::c_api::parts::begin_cell_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied = apply_set_blank(wb, sheet_index, row, col);
  return formulon::c_api::parts::finish_cell_edit(wb, applied, formulon::EditPasses{1U, false});
}

extern "C" fm_status_t fm_sheet_set_value(fm_workbook_t* wb, size_t sheet_index, uint32_t row, uint32_t col,
                                          const fm_value_t* value) {
  clear_last_error();
  if (wb == nullptr) {
    return null_argument("wb");
  }
  if (value == nullptr) {
    return null_argument("value");
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_set_value(row, col, value); rc != 0) {
    return rc;
  }
  const formulon::EditPasses passes =
      value->kind == FM_VALUE_KIND_PICTURE ? formulon::EditPasses{1U, true} : formulon::EditPasses{1U, false};
  if (fm_status_t gate = formulon::c_api::parts::begin_cell_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  if (value->kind != FM_VALUE_KIND_BLANK) {
    grow_table_for_entry(wb, sheet_index, formulon::MergeRange{row, col, row, col});
  }
  const fm_status_t applied = apply_set_value(wb, sheet_index, row, col, value);
  return formulon::c_api::parts::finish_cell_edit(wb, applied, passes);
}

extern "C" fm_status_t fm_sheet_set_formula(fm_workbook_t* wb, size_t sheet_index, uint32_t row, uint32_t col,
                                            const char* formula) {
  clear_last_error();
  if (wb == nullptr) {
    return null_argument("wb");
  }
  if (formula == nullptr) {
    return null_argument("formula");
  }
  if (auto rc = check_sheet_cell(wb, sheet_index, SheetUse::kWorksheet, row, col); rc != 0) {
    return rc;
  }
  // A text-formatted cell takes the formula as text, unparsed.
  if (shows_text_format(wb, sheet_index, row, col)) {
    return fm_sheet_set_text(wb, sheet_index, row, col, entered_formula_text(formula).c_str());
  }
  std::string bound;
  formulon::PreparedFormula parsed;
  if (auto rc = check_set_formula(wb, sheet_index, row, col, formula, &bound, &parsed); rc != 0) {
    return rc;
  }
  // One prepared form serves the closure check and the write; it depends only on the book's file name.
  formulon::PreparedFormula prepared = wb->workbook_before_refresh_on_load().prepare_formula(
      std::move(bound), formulon::Workbook::FormulaSource::kEntered, &parsed);
  const formulon::Workbook& before = wb->workbook_before_refresh_on_load();
  const formulon::MergeRange cell{row, col, row, col};
  const formulon::MergeRange reach =
      entry_reach(before, sheet_index, row, col, before.plan_table_growth(sheet_index, cell));
  const formulon::EditSettle settle = formulon::c_api::parts::formula_edit_settle(
      wb, sheet_index, reach.first_row, reach.first_col, reach.last_row, reach.last_col, prepared);
  if (fm_status_t gate = formulon::c_api::parts::begin_cell_edit(wb, settle); gate != 0) {
    return gate;
  }
  grow_table_for_entry(wb, sheet_index, cell);
  formulon::MergeRange written{row, col, row, col};
  const fm_status_t applied = apply_set_formula(wb, sheet_index, row, col, std::move(prepared), true, &written);
  return formulon::c_api::parts::finish_formula_entry(wb, applied, sheet_index, written);
}

// ---------------------------------------------------------------------------
// Block write
// ---------------------------------------------------------------------------

namespace {

// The built-in number format ids of `fm_cell_date_format_t`, indexed by the enum.
constexpr std::uint16_t kDateFormatIds[] = {0U, 14U, 22U, 21U};

// A formula cell of a block after its check: the bound formula, or the text a text-formatted cell takes.
struct BlockFormula {
  bool as_text;
  std::string text;
};

// Check part of one block cell; a formula cell appends its entry to `*formulas`.
fm_status_t check_block_cell(fm_workbook_t* wb, size_t sheet_index, uint32_t row, uint32_t col,
                             const fm_cell_entry_t& entry, std::vector<BlockFormula>* formulas) {
  if (entry.formula != nullptr) {
    if (entry.date_format != FM_CELL_DATE_FORMAT_NONE) {
      return invalid_argument("date_format needs a number value", "date_format=" + std::to_string(entry.date_format));
    }
    if (shows_text_format(wb, sheet_index, row, col)) {
      std::string text = entered_formula_text(entry.formula);
      if (auto rc = validate_set_text(row, col, text.c_str()); rc != 0) {
        return rc;
      }
      formulas->push_back(BlockFormula{true, std::move(text)});
      return 0;
    }
    std::string bound;
    if (auto rc = check_set_formula(wb, sheet_index, row, col, entry.formula, &bound, nullptr); rc != 0) {
      return rc;
    }
    formulas->push_back(BlockFormula{false, std::move(bound)});
    return 0;
  }
  if (auto rc = check_set_value(row, col, &entry.value); rc != 0) {
    return rc;
  }
  if (entry.value.kind == FM_VALUE_KIND_PICTURE && wb->workbook().picture_entry(entry.value.u.picture_id) == nullptr) {
    return not_found("picture id names no picture of this workbook",
                     "picture_id=" + std::to_string(entry.value.u.picture_id));
  }
  if (entry.date_format < FM_CELL_DATE_FORMAT_NONE || entry.date_format > FM_CELL_DATE_FORMAT_TIME) {
    return invalid_argument("date_format is not a cell date format",
                            "date_format=" + std::to_string(entry.date_format));
  }
  if (entry.date_format != FM_CELL_DATE_FORMAT_NONE && entry.value.kind != FM_VALUE_KIND_NUMBER) {
    return invalid_argument("date_format needs a number value", "date_format=" + std::to_string(entry.date_format));
  }
  return 0;
}

// True when the block's only cell among the data rows of its table column is (`row`, `col`).
bool is_only_cell_in_table_column(const formulon::Workbook& book, size_t sheet_index, const fm_cell_rect_t& rect,
                                  uint32_t row, uint32_t col) {
  const formulon::MergeRange reach = entry_reach(book, sheet_index, row, col);
  return std::min(reach.last_row, rect.last_row) == std::max(reach.first_row, rect.first_row);
}

// Writes one block cell the way its single setter does; `fill` is the single-entry fill of a formula cell.
fm_status_t apply_block_cell(fm_workbook_t* wb, size_t sheet_index, uint32_t row, uint32_t col,
                             const fm_cell_entry_t& entry, const BlockFormula* formula, bool fill) {
  if (formula == nullptr) {
    if (auto rc = apply_set_value(wb, sheet_index, row, col, &entry.value); rc != 0) {
      return rc;
    }
    return entry.date_format == FM_CELL_DATE_FORMAT_NONE
               ? 0
               : take_entry_number_format(wb, sheet_index, row, col,
                                          kDateFormatIds[static_cast<std::size_t>(entry.date_format)]);
  }
  if (formula->as_text) {
    return apply_set_text(wb, sheet_index, row, col, formula->text.c_str());
  }
  formulon::PreparedFormula prepared =
      wb->workbook_before_refresh_on_load().prepare_formula(formula->text, formulon::Workbook::FormulaSource::kEntered);
  formulon::MergeRange written{row, col, row, col};
  return apply_set_formula(wb, sheet_index, row, col, std::move(prepared), fill, &written);
}

// The header cells of the tables on `sheet_index` that lie inside `rect`.
std::vector<formulon::MergeRange> header_cells_in(const formulon::Workbook& book, size_t sheet_index,
                                                  const fm_cell_rect_t& rect) {
  std::vector<formulon::MergeRange> out;
  for (const formulon::TableMetadata& meta : book.tables()) {
    const std::optional<formulon::MergeRange> table = formulon::parse_a1_rectangle(meta.ref);
    if (meta.sheet_index != sheet_index || !meta.header_row || !table || table->first_row < rect.first_row ||
        table->first_row > rect.last_row) {
      continue;
    }
    const std::uint32_t first = std::max(table->first_col, rect.first_col);
    const std::uint32_t last = std::min(table->last_col, rect.last_col);
    if (first <= last) {
      out.push_back(formulon::MergeRange{table->first_row, first, table->first_row, last});
    }
  }
  return out;
}

// Applies a checked block: the non-header cells row-major, then the header cells, then the calculated-column decision.
fm_status_t apply_cell_block(fm_workbook_t* wb, size_t sheet_index, const fm_cell_rect_t& rect,
                             const fm_cell_entry_t* cells, const std::vector<BlockFormula>& formulas) {
  const std::vector<formulon::MergeRange> headers = header_cells_in(wb->workbook(), sheet_index, rect);
  const auto is_header = [&](uint32_t row, uint32_t col) {
    return std::any_of(headers.begin(), headers.end(), [&](const formulon::MergeRange& h) {
      return row == h.first_row && col >= h.first_col && col <= h.last_col;
    });
  };
  for (const bool header_pass : {false, true}) {
    if (header_pass && headers.empty()) {
      break;
    }
    std::size_t index = 0;
    std::size_t next_formula = 0;
    for (std::uint32_t row = rect.first_row; row <= rect.last_row; ++row) {
      for (std::uint32_t col = rect.first_col; col <= rect.last_col; ++col) {
        const fm_cell_entry_t& entry = cells[index++];
        const BlockFormula* formula = entry.formula != nullptr ? &formulas[next_formula++] : nullptr;
        if (is_header(row, col) != header_pass) {
          continue;
        }
        const bool fill = formula != nullptr && !formula->as_text &&
                          is_only_cell_in_table_column(wb->workbook(), sheet_index, rect, row, col);
        if (auto rc = apply_block_cell(wb, sheet_index, row, col, entry, formula, fill); rc != 0) {
          return rc;
        }
      }
    }
  }
  wb->workbook().decide_block_calculated_columns(
      sheet_index, formulon::MergeRange{rect.first_row, rect.first_col, rect.last_row, rect.last_col});
  return 0;
}

}  // namespace

extern "C" fm_status_t fm_sheet_set_cell_block(fm_workbook_t* wb, size_t sheet_index, const fm_cell_rect_t* rect,
                                               const fm_cell_entry_t* cells, size_t cell_count) {
  clear_last_error();
  if (wb == nullptr) {
    return null_argument("wb");
  }
  if (rect == nullptr) {
    return null_argument("rect");
  }
  if (cells == nullptr) {
    return null_argument("cells");
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet_rect(*rect); rc != 0) {
    return rc;
  }
  const std::uint64_t area = static_cast<std::uint64_t>(rect->last_row - rect->first_row + 1U) *
                             static_cast<std::uint64_t>(rect->last_col - rect->first_col + 1U);
  if (static_cast<std::uint64_t>(cell_count) != area) {
    return invalid_argument("cell_count must equal the area of rect",
                            "cell_count=" + std::to_string(cell_count) + " area=" + std::to_string(area));
  }
  if (area > formulon::kMaxRangeExpansionCells) {
    return set_binding_error(formulon::FormulonErrorCode::kSecurityResourceLimit, "rect is above the cell limit",
                             formulon::limit_context("cells", area, formulon::kMaxRangeExpansionCells));
  }
  const formulon::MergeRange block{rect->first_row, rect->first_col, rect->last_row, rect->last_col};
  if (auto rc = finish_status(wb->workbook().check_block_writable(sheet_index, block)); rc != 0) {
    return rc;
  }
  std::vector<BlockFormula> formulas;
  bool all_pictures = true;
  bool any_entry = false;
  std::size_t index = 0;
  for (std::uint32_t row = rect->first_row; row <= rect->last_row; ++row) {
    for (std::uint32_t col = rect->first_col; col <= rect->last_col; ++col) {
      const fm_cell_entry_t& entry = cells[index++];
      if (auto rc = check_block_cell(wb, sheet_index, row, col, entry, &formulas); rc != 0) {
        note_cell_in_error(row, col);
        return rc;
      }
      all_pictures = all_pictures && entry.formula == nullptr && entry.value.kind == FM_VALUE_KIND_PICTURE;
      any_entry = any_entry || entry.formula != nullptr || entry.value.kind != FM_VALUE_KIND_BLANK;
    }
  }
  // The first formula that may close a cycle settles pending cells first.
  formulon::EditSettle settle = formulon::EditSettle::kWhenCounting;
  if (!formulas.empty() && formulon::c_api::parts::formula_edit_probes_closure(wb)) {
    std::size_t next_formula = 0;
    index = 0;
    for (std::uint32_t row = rect->first_row; row <= rect->last_row && settle == formulon::EditSettle::kWhenCounting;
         ++row) {
      for (std::uint32_t col = rect->first_col; col <= rect->last_col; ++col) {
        if (cells[index++].formula == nullptr) {
          continue;
        }
        const BlockFormula& formula = formulas[next_formula++];
        if (formula.as_text) {
          continue;
        }
        // Prepared again at apply; preparation depends only on the book's file name.
        const formulon::PreparedFormula prepared = wb->workbook_before_refresh_on_load().prepare_formula(
            formula.text, formulon::Workbook::FormulaSource::kEntered);
        settle = formulon::c_api::parts::formula_edit_settle(wb, sheet_index, row, col, rect->first_row,
                                                             rect->first_col, rect->last_row, rect->last_col, prepared);
        if (settle != formulon::EditSettle::kWhenCounting) {
          break;
        }
      }
    }
  }
  if (fm_status_t gate = formulon::c_api::parts::begin_cell_edit(wb, settle); gate != 0) {
    return gate;
  }
  if (any_entry) {
    grow_table_for_entry(wb, sheet_index, block);
  }
  const fm_status_t applied = apply_cell_block(wb, sheet_index, *rect, cells, formulas);
  if (!formulas.empty()) {
    return formulon::c_api::parts::finish_formula_entry(wb, applied, sheet_index, block);
  }
  return formulon::c_api::parts::finish_cell_edit(wb, applied, formulon::EditPasses{1U, all_pictures});
}

// ---------------------------------------------------------------------------
// Cell read
// ---------------------------------------------------------------------------

extern "C" fm_status_t fm_sheet_get_value(const fm_workbook_t* wb, size_t sheet_index, uint32_t row, uint32_t col,
                                          fm_value_t* out) {
  clear_last_error();
  if (out == nullptr) {
    return null_argument();
  }
  if (auto rc = check_sheet_cell(wb, sheet_index, SheetUse::kWorksheet, row, col); rc != 0) {
    return rc;
  }
  if (auto rc = ensure_calculated(wb); rc != 0) {
    return rc;
  }
  // `resolve_cell_value` is the spill-aware accessor: phantoms of a
  // dynamic-array spill surface their array cell rather than the raw
  // (blank) cached value.
  const formulon::Value v = wb->workbook().sheet(sheet_index).resolve_cell_value(row, col);
  // The returned text pointer is valid until the next read on this handle
  // (see `formulon_c.h`).
  TextStore& store = fresh_read_scratch(wb);
  value_to_fm(v, store, out);
  return 0;
}

extern "C" fm_status_t fm_sheet_get_lambda_text(const fm_workbook_t* wb, size_t sheet_index, uint32_t row, uint32_t col,
                                                int32_t* out_present, const char** out_text) {
  clear_last_error();
  if (out_present == nullptr || out_text == nullptr) {
    return null_argument();
  }
  *out_present = 0;
  *out_text = nullptr;
  if (auto rc = check_sheet_cell(wb, sheet_index, SheetUse::kWorksheet, row, col); rc != 0) {
    return rc;
  }
  const formulon::Cell* cell = wb->workbook().sheet(sheet_index).cell_at(row, col);
  if (cell == nullptr || !cell->cached_value.is_lambda()) {
    return 0;
  }
  const formulon::eval::LambdaValue* lv = cell->cached_value.as_lambda();
  if (lv == nullptr) {
    return null_field("lambda");
  }
  std::string formatted =
      with_formula_prefix(wb->workbook().spell_book_qualifiers(formulon::eval::format_lambda_value(*lv)));
  // Read-path scratch: cleared per call so the lambda text does not
  // accumulate across repeated reads. The returned pointer is valid until
  // the next read on this handle (see `formulon_c.h`).
  *out_text = publish_scratch(wb, std::move(formatted));
  *out_present = 1;
  return 0;
}

// ---------------------------------------------------------------------------
// Iteration / dump
// ---------------------------------------------------------------------------
//
// Sheets are stored row-sparse (`unordered_map<row, RowCells>`); bindings
// see a flat enumeration indexed through per-row running counts, so an
// area-sized run of formatted blanks costs one entry per row. The cache is
// purely an optimisation; correctness does not depend on it.

namespace formulon {
namespace c_api {
namespace parts {

// The legacy array block `(row, col)` is a non-anchor member of: every member reads the block's one formula, as
// Excel's `Range.Formula` does. A spill child is not a member and reads no formula.
std::optional<formulon::Workbook::ArrayFormulaInfo> array_member(const formulon::Workbook& book,
                                                                 std::size_t sheet_index, std::uint32_t row,
                                                                 std::uint32_t col) {
  std::optional<formulon::Workbook::ArrayFormulaInfo> info = book.array_formula_at(sheet_index, row, col);
  if (info && info->anchor_row == row && info->anchor_col == col) {
    info.reset();
  }
  return info;
}

}  // namespace parts
}  // namespace c_api
}  // namespace formulon

namespace {

// The per-row running counts of every enumerated coordinate on `sheet`: stored
// cells, style-run columns (formatted blanks) and spill phantoms, rows
// ascending. A cleared unformatted cell is gone and not listed; unwritten
// columns are not enumerated. This matches `Sheet::cell_count`.
const std::vector<formulon::Sheet::EnumerationRow>& cached_cell_rows(const fm_workbook_t* wb, std::size_t sheet_index) {
  const formulon::Sheet& sheet = wb->workbook().sheet(sheet_index);
  const std::uint64_t revision = sheet.cell_enumeration_revision();
  auto& caches = wb->cell_enumeration_cache;

  // Reuse an entry for this sheet even when its revision changed: rebuilding
  // in place preserves the other sheet's warm entry. Promote a slot-1 hit so
  // the next lookup follows the hot path.
  for (std::size_t i = 0; i < caches.size(); ++i) {
    auto& cache = caches[i];
    if (cache.sheet_index != sheet_index) {
      continue;
    }
    if (cache.revision != revision) {
      cache.rows = sheet.cell_enumeration_rows();
      cache.revision = revision;
    }
    if (i != 0U) {
      std::swap(caches[0], cache);
    }
    return caches[0].rows;
  }

  // Collect before evicting the least-recently-used entry.
  std::vector<formulon::Sheet::EnumerationRow> rows = sheet.cell_enumeration_rows();
  caches[1] = std::move(caches[0]);
  caches[0].rows = std::move(rows);
  caches[0].sheet_index = sheet_index;
  caches[0].revision = revision;
  return caches[0].rows;
}

}  // namespace

// `fm_sheet_get_cell_count` is now emitted by the binding codegen (see
// `src/c_api/generated/sheet_counts.cpp`).

extern "C" fm_status_t fm_sheet_get_cell_at(const fm_workbook_t* wb, size_t sheet_index, size_t idx, uint32_t* out_row,
                                            uint32_t* out_col, const char** out_formula, fm_value_t* out_value) {
  clear_last_error();
  if (out_row == nullptr || out_col == nullptr || out_value == nullptr) {
    return null_argument();
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  // Spill phantoms are known only once the sheet is calculated.
  if (auto rc = ensure_calculated(wb); rc != 0) {
    return rc;
  }
  const formulon::Sheet& sheet = wb->workbook().sheet(sheet_index);
  // The per-row counts are cached on the handle until the Sheet's
  // enumeration revision changes, so a `cell_count` / `cell_at(0..N)` pass
  // collects them once; each call then finds its row by binary search and
  // walks that row alone.
  const auto& rows = cached_cell_rows(wb, sheet_index);
  const std::size_t total = rows.empty() ? 0U : static_cast<std::size_t>(rows.back().end);
  if (auto rc = check_index(idx, total, "index"); rc != 0) {
    return rc;
  }
  const auto row_it =
      std::upper_bound(rows.begin(), rows.end(), static_cast<std::uint64_t>(idx),
                       [](std::uint64_t key, const formulon::Sheet::EnumerationRow& entry) { return key < entry.end; });
  const std::uint64_t row_start = row_it == rows.begin() ? 0U : std::prev(row_it)->end;
  const std::uint32_t row = row_it->row;
  const std::optional<std::uint32_t> found_col = sheet.cell_enumeration_col(row, idx - row_start);
  if (!found_col) {
    return check_index(idx, 0U, "index");
  }
  const std::uint32_t col = *found_col;
  *out_row = row;
  *out_col = col;
  // `(row, col)` may be a spill phantom, which has no stored `Cell`: that is
  // a normal case here, not an error. Phantoms carry no formula text and
  // their value is resolved below via `resolve_cell_value`. Only a stored
  // cell can contribute a formula pointer.
  const formulon::Cell* cell = sheet.cell_at(row, col);
  std::uint32_t formula_row = row;
  std::uint32_t formula_col = col;
  if (const auto block = (cell == nullptr || cell->formula_text.empty())
                             ? array_member(wb->workbook(), sheet_index, row, col)
                             : std::nullopt) {
    formula_row = block->anchor_row;
    formula_col = block->anchor_col;
    cell = sheet.cell_at(formula_row, formula_col);
  }
  const formulon::DataTable* table =
      cell != nullptr && !cell->formula_text.empty() ? nullptr : sheet.data_table_covering(row, col);
  // `out_value`'s text payload goes to `read_scratch` (cleared per call,
  // valid until the next read), as does a formula the workbook respells;
  // any other formula points into the cell's own `formula_text`.
  TextStore& store = fresh_read_scratch(wb);
  if (out_formula != nullptr) {
    *out_formula = (cell != nullptr && !cell->formula_text.empty())
                       ? display_formula(wb->workbook(), cell->formula_text, store,
                                         table_display_name_at(wb->workbook(), sheet_index, formula_row, formula_col))
                       : nullptr;
  }
  // Use the spill-aware accessor so phantoms surface their owning anchor's
  // value. The phantoms themselves are still indexed via `cell_at`'s
  // implicit default cells; users that want only stored formulae filter
  // by `out_formula != NULL`.
  const formulon::Value v = sheet.resolve_cell_value(row, col);
  if (out_formula != nullptr && table != nullptr) {
    *out_formula = store.emplace_back(formulon::data_table_formula_text(*table)).c_str();
  }
  value_to_fm(v, store, out_value);
  return 0;
}

// ---------------------------------------------------------------------------
// Dynamic-array spill payload
// ---------------------------------------------------------------------------

extern "C" fm_status_t fm_sheet_get_spill(const fm_workbook_t* wb, std::size_t sheet_index, std::uint32_t row,
                                          std::uint32_t col, std::int32_t* out_present, fm_spill_info_t* out) {
  clear_last_error();
  if (out_present == nullptr) {
    return null_argument("out_present");
  }
  if (out == nullptr) {
    return null_argument();
  }
  if (auto rc = check_sheet_cell(wb, sheet_index, SheetUse::kWorksheet, row, col); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*out); rc != 0) {
    return rc;
  }
  if (auto rc = ensure_calculated(wb); rc != 0) {
    return rc;
  }
  reset_record(out);
  out->cause = FM_SPILL_CAUSE_ABSENT;
  *out_present = 0;
  const auto& s = wb->workbook().sheet(sheet_index);
  // A legacy array block is not a spill, whichever of its cells is asked.
  if (wb->workbook().array_formula_at(sheet_index, row, col)) {
    return 0;
  }
  // Try anchor lookup first; fall back to phantom-coverage map.
  const formulon::SpillRegion* region = s.spill_region_at_anchor(row, col);
  if (region == nullptr) {
    region = s.spill_region_covering(row, col);
  }
  if (region == nullptr) {
    if (const auto blocked = s.blocked_spill_footprint_at(row, col)) {
      // A footprint past the edge is clipped to the grid.
      const std::uint32_t rows = std::min(blocked->rows, formulon::Sheet::kMaxRows - blocked->anchor_row);
      const std::uint32_t cols = std::min(blocked->cols, formulon::Sheet::kMaxCols - blocked->anchor_col);
      out->anchor = fm_cell_address_t{blocked->anchor_row, blocked->anchor_col};
      out->rect = cell_rect_from_extent(blocked->anchor_row, blocked->anchor_col, rows, cols);
      out->blocked = 1;
      out->cause = to_c(blocked->cause);
      *out_present = 1;
      return 0;
    }
    // A PivotTable report is reported at its anchor only; its other cells are ordinary cells.
    for (const auto& table : s.pivot_tables()) {
      if (table == nullptr || table->anchor_row() != row || table->anchor_col() != col) {
        continue;
      }
      if (pivot_spill_info(*table, out)) {
        *out_present = 1;
      }
      return 0;
    }
    return 0;
  }
  out->anchor = fm_cell_address_t{region->anchor_row, region->anchor_col};
  out->rect = cell_rect_from_extent(region->anchor_row, region->anchor_col, region->rows, region->cols);
  *out_present = 1;
  return 0;
}

// ---------------------------------------------------------------------------
// Legacy array (CSE) formulas
// ---------------------------------------------------------------------------

extern "C" fm_status_t fm_sheet_get_array_formula(const fm_workbook_t* wb, std::size_t sheet_index, std::uint32_t row,
                                                  std::uint32_t col, std::int32_t* out_present,
                                                  fm_array_formula_info_t* out) {
  clear_last_error();
  if (out_present == nullptr) {
    return null_argument("out_present");
  }
  if (out == nullptr) {
    return null_argument();
  }
  if (auto rc = check_sheet_cell(wb, sheet_index, SheetUse::kWorksheet, row, col); rc != 0) {
    return rc;
  }
  if (auto rc = begin_record(out); rc != 0) {
    return rc;
  }
  *out_present = 0;
  const std::optional<formulon::Workbook::ArrayFormulaInfo> info =
      wb->workbook().array_formula_at(sheet_index, row, col);
  if (!info.has_value()) {
    return 0;
  }
  out->rect = cell_rect_from_extent(info->anchor_row, info->anchor_col, info->rows, info->cols);
  out->formula = publish_scratch(
      wb, display_formula_text(wb->workbook(), info->formula,
                               table_display_name_at(wb->workbook(), sheet_index, info->anchor_row, info->anchor_col)));
  *out_present = 1;
  return 0;
}

extern "C" fm_status_t fm_sheet_set_array_formula(fm_workbook_t* wb, std::size_t sheet_index,
                                                  const fm_cell_rect_t* range, const char* formula) {
  clear_last_error();
  if (wb == nullptr) {
    return null_argument("wb");
  }
  if (range == nullptr) {
    return null_argument("range");
  }
  if (formula == nullptr) {
    return null_argument("formula");
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet_index(wb, sheet_index); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet_rect(*range); rc != 0) {
    return rc;
  }
  const std::uint32_t row = range->first_row;
  const std::uint32_t col = range->first_col;
  const std::uint32_t rows = range->last_row - row + 1U;
  const std::uint32_t cols = range->last_col - col + 1U;
  // A text-formatted top-left cell makes every cell of the range take the formula as text, unparsed.
  if (shows_text_format(wb, sheet_index, row, col)) {
    return set_range_text(wb, sheet_index, *range, entered_formula_text(formula));
  }
  std::string bound;
  if (auto rc = check_entered_cell_formula(wb, sheet_index, row, col, formula,
                                           "row=" + std::to_string(row) + " col=" + std::to_string(col), &bound);
      rc != 0) {
    return rc;
  }
  // A one-cell array grows a table it meets and fills its column as an entry does; a larger block does neither
  // (measured).
  const formulon::Workbook& before = wb->workbook_before_refresh_on_load();
  const bool one_cell = rows == 1U && cols == 1U;
  const formulon::MergeRange cell{row, col, row, col};
  const std::optional<formulon::TableGrowth> growth =
      one_cell ? before.plan_table_growth(sheet_index, cell) : std::nullopt;
  const formulon::MergeRange reach = one_cell ? entry_reach(before, sheet_index, row, col, growth)
                                              : formulon::MergeRange{row, col, range->last_row, range->last_col};
  const formulon::EditSettle settle = formulon::c_api::parts::formula_edit_settle(
      wb, sheet_index, reach.first_row, reach.first_col, reach.last_row, reach.last_col, bound);
  if (fm_status_t gate = formulon::c_api::parts::begin_counted_edit(wb, settle); gate != 0) {
    return gate;
  }
  if (growth) {
    wb->workbook().grow_table(*growth);
  }
  formulon::MergeRange written = cell;
  const fm_status_t applied = apply_set_array_formula(wb, sheet_index, *range, rows, cols, std::move(bound), &written);
  return formulon::c_api::parts::finish_formula_entry(wb, applied, sheet_index, written);
}

// ---------------------------------------------------------------------------
// Formula text and range enumeration
// ---------------------------------------------------------------------------

namespace {

// Shared front half of the two formula getters: validates, resets the outs
// to absent, then copies the stored formula text (empty for a non-formula)
// out under the sheet lock.
fm_status_t read_stored_formula(const fm_workbook_t* wb, size_t sheet_index, std::uint32_t& row, std::uint32_t& col,
                                int32_t* out_present, const char** out_formula, std::string* out_text) {
  if (out_present == nullptr || out_formula == nullptr) {
    return null_argument();
  }
  *out_present = 0;
  *out_formula = nullptr;
  if (auto rc = check_sheet_index(wb, sheet_index); rc != 0) {
    return rc;
  }
  if (auto rc = check_cell_coord(row, col); rc != 0) {
    return rc;
  }
  formulon::Sheet::CellRead read;
  const formulon::Sheet& sheet = wb->workbook().sheet(sheet_index);
  if (const auto block = array_member(wb->workbook(), sheet_index, row, col)) {
    row = block->anchor_row;
    col = block->anchor_col;
  }
  sheet.read_formula_cell(row, col, read);
  out_text->assign(read.formula_text());
  if (const formulon::DataTable* table = sheet.data_table_covering(row, col); out_text->empty() && table != nullptr) {
    *out_text = formulon::data_table_formula_text(*table);
  }
  return 0;
}

}  // namespace

extern "C" fm_status_t fm_sheet_get_formula(const fm_workbook_t* wb, size_t sheet_index, uint32_t row, uint32_t col,
                                            int32_t* out_present, const char** out_formula) {
  clear_last_error();
  std::string text;
  if (out_present == nullptr || out_formula == nullptr) {
    return null_argument();
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = read_stored_formula(wb, sheet_index, row, col, out_present, out_formula, &text); rc != 0) {
    return rc;
  }
  if (text.empty()) {
    return 0;
  }
  *out_present = 1;
  *out_formula = publish_scratch(
      wb, display_formula_text(wb->workbook(), text, table_display_name_at(wb->workbook(), sheet_index, row, col)));
  return 0;
}

extern "C" fm_status_t fm_sheet_get_formula_r1c1(const fm_workbook_t* wb, size_t sheet_index, uint32_t row,
                                                 uint32_t col, int32_t* out_present, const char** out_formula) {
  clear_last_error();
  std::string text;
  if (out_present == nullptr || out_formula == nullptr) {
    return null_argument();
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = read_stored_formula(wb, sheet_index, row, col, out_present, out_formula, &text); rc != 0) {
    return rc;
  }
  if (text.empty()) {
    return 0;
  }
  formulon::Arena arena;
  const formulon::parser::AstNode* root = formulon::parser::parse_strict(formulon::strip_formula_prefix(text), arena);
  if (root == nullptr) {
    return set_binding_error(formulon::FormulonErrorCode::kParserUnexpectedToken, "stored formula does not parse",
                             "row=" + std::to_string(row) + " col=" + std::to_string(col));
  }
  const formulon::sheet_names::NameList table_list = formulon::sheet_names::table_name_list(wb->workbook().tables());
  const formulon::parser::StructuredRefDisplay display{table_display_name_at(wb->workbook(), sheet_index, row, col),
                                                       &table_list};
  *out_present = 1;
  *out_formula = publish_scratch(wb, with_formula_prefix(wb->workbook().spell_book_qualifiers(
                                         formulon::parser::format_formula_r1c1(*root, row, col, &display))));
  return 0;
}
