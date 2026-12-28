//
// C ABI - cell and formula read entry points (get_value, get_lambda_text, get_cell_at, get_spill,
// get_array_formula, get_formula, get_formula_r1c1).

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <iterator>
#include <optional>
#include <string>
#include <utility>
#include <vector>

#include "auto_filter.h"
#include "c_api/formulon_c.h"
#include "c_api/parts/cell_range.h"
#include "c_api/parts/common.h"
#include "c_api/parts/enum_map.h"
#include "c_api/parts/pivot_internal.h"
#include "c_api/parts/struct_v1_sizes.h"
#include "cell.h"
#include "eval/lambda_format.h"
#include "eval/lambda_value.h"
#include "parser/ast_format_r1c1.h"
#include "parser/parser.h"
#include "phonetic.h"
#include "sheet.h"
#include "sheet_name.h"
#include "styles.h"
#include "table.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/formula_text.h"
#include "value.h"
#include "workbook.h"

using formulon::c_api::parts::array_member;
using formulon::c_api::parts::begin_record;
using formulon::c_api::parts::cell_context;
using formulon::c_api::parts::cell_rect_from_extent;
using formulon::c_api::parts::check_cell_coord;
using formulon::c_api::parts::check_index;
using formulon::c_api::parts::check_record_size;
using formulon::c_api::parts::check_sheet;
using formulon::c_api::parts::check_sheet_cell;
using formulon::c_api::parts::check_wb_pointers;
using formulon::c_api::parts::clear_last_error;
using formulon::c_api::parts::display_formula;
using formulon::c_api::parts::display_formula_text;
using formulon::c_api::parts::ensure_calculated;
using formulon::c_api::parts::fresh_read_scratch;
using formulon::c_api::parts::null_argument;
using formulon::c_api::parts::pivot_spill_info;
using formulon::c_api::parts::publish_scratch;
using formulon::c_api::parts::reset_record;
using formulon::c_api::parts::set_binding_error;
using formulon::c_api::parts::SheetUse;
using formulon::c_api::parts::table_display_name_at;
using formulon::c_api::parts::TextStore;
using formulon::c_api::parts::to_c;
using formulon::c_api::parts::value_to_fm;
using formulon::c_api::parts::with_formula_prefix;

// ---------------------------------------------------------------------------
// Cell read
// ---------------------------------------------------------------------------

extern "C" fm_status_t fm_sheet_get_value(const fm_workbook_t* wb, size_t sheet_index, uint32_t row, uint32_t col,
                                          fm_value_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out}); rc != 0) {
    return rc;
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
  if (out_present != nullptr) {
    *out_present = 0;
  }
  if (out_text != nullptr) {
    *out_text = nullptr;
  }
  if (auto rc = check_wb_pointers(wb, {out_present, out_text}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet_cell(wb, sheet_index, SheetUse::kWorksheet, row, col); rc != 0) {
    return rc;
  }
  const formulon::Cell* cell = wb->workbook().sheet(sheet_index).cell_at(row, col);
  if (cell == nullptr || !cell->cached_value.is_lambda()) {
    return 0;
  }
  const formulon::eval::LambdaValue* lv = cell->cached_value.as_lambda();
  if (lv == nullptr) {
    return set_binding_error(formulon::FormulonErrorCode::kInvalidArgument, "the cell's lambda value is missing",
                             "lambda=NULL");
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

// `fm_sheet_get_cell_count` is emitted by the binding codegen
// (`src/c_api/generated/sheet_counts.cpp`).

extern "C" fm_status_t fm_sheet_get_cell_at(const fm_workbook_t* wb, size_t sheet_index, size_t idx, uint32_t* out_row,
                                            uint32_t* out_col, const char** out_formula, fm_value_t* out_value) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_row, out_col, out_value}); rc != 0) {
    return rc;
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
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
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
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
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

// ---------------------------------------------------------------------------
// Formula text and range enumeration
// ---------------------------------------------------------------------------

namespace {

// Shared front half of the two formula getters: validates, resets the outs
// to absent, then copies the stored formula text (empty for a non-formula)
// out under the sheet lock.
fm_status_t read_stored_formula(const fm_workbook_t* wb, size_t sheet_index, std::uint32_t& row, std::uint32_t& col,
                                int32_t* out_present, const char** out_formula, std::string* out_text) {
  *out_present = 0;
  *out_formula = nullptr;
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
  if (auto rc = check_wb_pointers(wb, {out_present, out_formula}); rc != 0) {
    return rc;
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
  if (auto rc = check_wb_pointers(wb, {out_present, out_formula}); rc != 0) {
    return rc;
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
                             cell_context(row, col));
  }
  const formulon::sheet_names::NameList table_list = formulon::sheet_names::table_name_list(wb->workbook().tables());
  const formulon::parser::StructuredRefDisplay display{table_display_name_at(wb->workbook(), sheet_index, row, col),
                                                       &table_list};
  *out_present = 1;
  *out_formula = publish_scratch(wb, with_formula_prefix(wb->workbook().spell_book_qualifiers(
                                         formulon::parser::format_formula_r1c1(*root, row, col, &display))));
  return 0;
}
