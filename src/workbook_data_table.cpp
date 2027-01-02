//
// What-If data tables on `Workbook`: creating, removing and querying them,
// and the calculation that fills their result cells.
//
// A result cell is found by writing the substitution value into the input
// cell, recalculating through the engine (which re-evaluates only the cells
// that read the input), and reading the table's formula cell. The inputs are
// restored afterwards and one more recalc returns their dependents to their
// real values.

#include <cstddef>
#include <cstdint>
#include <mutex>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_set>
#include <utility>
#include <vector>

#include "eval/function_registry.h"
#include "eval/host_call.h"
#include "eval/recalc_engine.h"
#include "eval/recalc_reentry.h"
#include "sheet.h"
#include "utils/error.h"
#include "utils/rect_iterator.h"
#include "utils/resource_budget.h"
#include "utils/status_macros.h"
#include "workbook.h"
#include "workbook_internal.h"

namespace formulon {

namespace {

// A cell value that owns its text, so it survives the cell it was read from
// being rewritten.
struct OwnedValue {
  Value value = Value::blank();
  std::string text;
  bool is_text = false;

  static OwnedValue from(const Value& source) {
    // A picture reads as #VALUE! here; Excel's behaviour over a picture is not modelled.
    const Value v = picture_read_as_value_error(source);
    OwnedValue out;
    if (v.is_text()) {
      out.is_text = true;
      out.text = std::string(v.as_text());
    } else if (v.is_array() || v.is_ref() || v.is_lambda()) {
      out.value = Value::error(ErrorCode::Value);
    } else {
      out.value = v;
    }
    return out;
  }

  static OwnedValue error(ErrorCode code) { return from(Value::error(code)); }

  // A literal as its cell holds it, to put back: a picture stays a picture.
  static OwnedValue literal(const Value& source) {
    if (!source.is_picture()) {
      return from(source);
    }
    OwnedValue out;
    out.value = source;
    return out;
  }

  // A formula cell that is empty reads as 0 in a data table.
  static OwnedValue result_of(const Cell* cell) {
    if (cell == nullptr || cell->cached_value.is_blank()) {
      return from(Value::number(0.0));
    }
    return from(cell->cached_value);
  }
};

bool is_literal_scalar_slot(const Cell* cell) {
  return cell == nullptr || (!cell->dynamic_array && cell->array_block_rows == 0U);
}

// Whether any cell of `ref` is part of a legacy array block or a spill.
bool intersects_array_or_spill(const Sheet& sheet, const MergeRange& ref) {
  for (const utils::RectCoord at : utils::RectRange(ref.first_row, ref.first_col, ref.last_row, ref.last_col)) {
    const std::uint32_t row = at.row;
    const std::uint32_t col = at.col;
    if (!is_literal_scalar_slot(sheet.cell_at(row, col)) || sheet.array_block_covering(row, col).has_value() ||
        sheet.committed_spill_footprint_covering(row, col).has_value()) {
      return true;
    }
  }
  return false;
}

// One input cell of a table, swapped to substitution values and put back.
class InputCell {
 public:
  InputCell(Workbook& wb, std::size_t sheet_index, const DataTableInput& input)
      : wb_(wb), sheet_(sheet_index), row_(input.row), col_(input.col) {
    const Cell* cell = wb.sheet(sheet_index).cell_at(row_, col_);
    // A formatted blank is present: writing the blank back returns it to its style run.
    present_ = wb.sheet(sheet_index).has_cell_or_style(row_, col_);
    if (cell != nullptr) {
      formula_ = cell->formula_text;
      dynamic_ = cell->dynamic_array;
      original_ = OwnedValue::literal(cell->cached_value);
      phonetic_runs_ = cell->phonetic_runs();
      phonetic_props_ = cell->phonetic_props;
      phonetic_present_ = cell->phonetic_present;
      format_runs_ = cell->format_runs();
      rich_value_ = wb.sheet(sheet_index).rich_value_at(row_, col_);
    }
  }

  Expected<void, Error> set(const OwnedValue& v) { return write(v); }

  Expected<void, Error> restore() {
    if (formula_.empty()) {
      RETURN_IF_ERROR(write(original_));
      Sheet& sheet = wb_.sheet(sheet_);
      if (!present_) {
        sheet.erase_cell(row_, col_);
      }
      if (!phonetic_runs_.empty() || phonetic_present_) {
        sheet.set_cell_phonetic_runs(row_, col_, phonetic_runs_);
        sheet.set_cell_phonetic_props(row_, col_, phonetic_props_, phonetic_present_);
      }
      if (!format_runs_.empty()) {
        sheet.set_cell_format_runs(row_, col_, format_runs_);
      }
      if (rich_value_.has_value()) {
        sheet.set_rich_value(row_, col_, *rich_value_);
      }
      return Expected<void, Error>::Ok();
    }
    RETURN_IF_ERROR(wb_.set_cell_formula(sheet_, row_, col_, formula_, Workbook::FormulaSource::kRendered));
    wb_.sheet(sheet_).set_cell_dynamic_array(row_, col_, dynamic_);
    return Expected<void, Error>::Ok();
  }

 private:
  Expected<void, Error> write(const OwnedValue& v) {
    return v.is_text ? wb_.set_cell_text(sheet_, row_, col_, v.text) : wb_.set_cell_value(sheet_, row_, col_, v.value);
  }

  Workbook& wb_;
  std::size_t sheet_;
  std::uint32_t row_;
  std::uint32_t col_;
  std::string formula_;
  bool dynamic_ = false;
  bool present_ = false;
  OwnedValue original_;
  std::vector<PhoneticRun> phonetic_runs_;
  PhoneticProperties phonetic_props_;
  bool phonetic_present_ = false;
  std::vector<TextRun> format_runs_;
  std::optional<OpaqueRichValue> rich_value_;
};

// Whether `input` can take substitution values: present, not deleted, on the
// grid, outside every data table's results, and not part of an array or spill.
bool input_usable(const Sheet& sheet, const DataTableInput& input) {
  return input.present && !input.deleted && Sheet::coord_in_grid(input.row, input.col) &&
         sheet.data_table_covering(input.row, input.col) == nullptr &&
         sheet.spill_region_covering(input.row, input.col) == nullptr &&
         is_literal_scalar_slot(sheet.cell_at(input.row, input.col));
}

OwnedValue read_header(const Sheet& sheet, std::uint32_t row, std::uint32_t col) {
  const Cell* cell = sheet.cell_at(row, col);
  return OwnedValue::from(cell != nullptr ? cell->cached_value : Value::blank());
}

OwnedValue read_result(const Sheet& sheet, std::uint32_t row, std::uint32_t col) {
  return OwnedValue::result_of(sheet.cell_at(row, col));
}

std::uint64_t cell_count(const MergeRange& ref) {
  return static_cast<std::uint64_t>(ref.last_row - ref.first_row + 1U) * (ref.last_col - ref.first_col + 1U);
}

// The result grid of `table`, row-major over its `ref`. A table without a
// header row and column, or one whose recalc passes would exceed `passes`,
// is skipped (`computed == false`) and keeps its cached results; one whose
// input cell is unusable yields errors.
struct TableResult {
  bool computed = false;
  std::uint32_t cols = 0;
  std::vector<OwnedValue> cells;
};

Expected<TableResult, Error> compute_table(Workbook& wb, std::size_t sheet_index, const DataTable& table,
                                           const eval::FunctionRegistry& registry, ResourceBudget& passes,
                                           eval::RecalcEngine::LendCyclePriors& priors) {
  TableResult result;
  const MergeRange& ref = table.ref;
  if (ref.first_row == 0U || ref.first_col == 0U ||
      ResourceBudget(kMaxDataTableCells, "data_table_cells").would_exceed(cell_count(ref))) {
    return result;
  }
  const std::uint32_t rows = ref.last_row - ref.first_row + 1U;
  const std::uint32_t cols = ref.last_col - ref.first_col + 1U;
  const std::uint32_t top = ref.first_row - 1U;
  const std::uint32_t left = ref.first_col - 1U;
  const DataTableInput row_in = table.row_input();
  const DataTableInput col_in = table.col_input();
  const bool needs_row_in = table.two_dimensional || table.row_oriented;
  const bool needs_col_in = table.two_dimensional || !table.row_oriented;
  // One settle before the headers, then one per substitution.
  const std::uint64_t substitutions = needs_row_in && needs_col_in ? cell_count(ref) : needs_col_in ? rows : cols;
  if (!passes.consume(1U + substitutions)) {
    return result;
  }
  result.computed = true;
  result.cols = cols;
  result.cells.assign(static_cast<std::size_t>(rows) * cols, OwnedValue::error(ErrorCode::Ref));

  const Sheet& sheet = wb.sheet(sheet_index);
  if ((needs_row_in && (!input_usable(sheet, row_in) || contains(ref, row_in.row, row_in.col))) ||
      (needs_col_in && (!input_usable(sheet, col_in) || contains(ref, col_in.row, col_in.col)))) {
    return result;
  }

  const auto settle = [&]() -> Expected<void, Error> {
    auto recalculated = wb.recalc_engine().recalc(wb, registry, CyclePass::kSkip);
    if (!recalculated) {
      return std::move(recalculated.error());
    }
    return Expected<void, Error>::Ok();
  };
  // A recalc under substituted inputs; a host function called there reports no caller.
  const auto settle_substituted = [&]() {
    const eval::HostEvalScope substitution(/*substitution=*/true);
    const eval::RecalcEngine::FreezeCycleState frozen_cycles(wb.recalc_engine());
    return settle();
  };
  // An earlier table leaves its inputs' dependents stale; settle them before
  // reading headers, which may depend on the inputs.
  RETURN_IF_ERROR(settle());
  // Substitution overwrites the inputs outside any recalc.
  const auto sheet_id = static_cast<std::uint16_t>(sheet_index);
  if (needs_row_in) {
    priors.capture_input(eval::CellNodeId{sheet_id, row_in.row, row_in.col});
  }
  if (needs_col_in) {
    priors.capture_input(eval::CellNodeId{sheet_id, col_in.row, col_in.col});
  }

  // Headers are read before any substitution.
  std::vector<OwnedValue> top_values;
  std::vector<OwnedValue> left_values;
  top_values.reserve(cols);
  left_values.reserve(rows);
  for (std::uint32_t j = 0; j < cols; ++j) {
    top_values.push_back(read_header(sheet, top, ref.first_col + j));
  }
  for (std::uint32_t i = 0; i < rows; ++i) {
    left_values.push_back(read_header(sheet, ref.first_row + i, left));
  }

  const auto at = [&](std::uint32_t i, std::uint32_t j) -> OwnedValue& {
    return result.cells[static_cast<std::size_t>(i) * cols + j];
  };

  // The loops stop at the first failure; the inputs are restored either way.
  Expected<void, Error> status = Expected<void, Error>::Ok();
  if (needs_row_in && needs_col_in) {
    InputCell row_cell(wb, sheet_index, row_in);
    InputCell col_cell(wb, sheet_index, col_in);
    for (std::uint32_t i = 0; i < rows && status; ++i) {
      for (std::uint32_t j = 0; j < cols && status; ++j) {
        status = row_cell.set(top_values[j]);
        if (status) {
          status = col_cell.set(left_values[i]);
        }
        if (status) {
          status = settle_substituted();
        }
        if (status) {
          at(i, j) = read_result(sheet, top, left);
        }
      }
    }
    auto restored_col = col_cell.restore();
    auto restored_row = row_cell.restore();
    if (status && !restored_col) {
      status = std::move(restored_col);
    }
    if (status && !restored_row) {
      status = std::move(restored_row);
    }
  } else if (needs_col_in) {
    InputCell cell(wb, sheet_index, col_in);
    for (std::uint32_t i = 0; i < rows && status; ++i) {
      status = cell.set(left_values[i]);
      if (status) {
        status = settle_substituted();
      }
      for (std::uint32_t j = 0; j < cols && status; ++j) {
        at(i, j) = read_result(sheet, top, ref.first_col + j);
      }
    }
    auto restored = cell.restore();
    if (status && !restored) {
      status = std::move(restored);
    }
  } else {
    InputCell cell(wb, sheet_index, row_in);
    for (std::uint32_t j = 0; j < cols && status; ++j) {
      status = cell.set(top_values[j]);
      if (status) {
        status = settle_substituted();
      }
      for (std::uint32_t i = 0; i < rows && status; ++i) {
        at(i, j) = read_result(sheet, ref.first_row + i, left);
      }
    }
    auto restored = cell.restore();
    if (status && !restored) {
      status = std::move(restored);
    }
  }
  if (!status) {
    return std::move(status.error());
  }
  return result;
}

// Dirties the formulas that read whether a cell of `ref` holds one, as its table's results do.
void mark_table_observers_dirty(const eval::RecalcEngine::LockedMutator& mutator, std::size_t sheet_index,
                                const Sheet& sheet, const MergeRange& ref) {
  for (const utils::RectCoord at : utils::RectRange(ref.first_row, ref.first_col, ref.last_row, ref.last_col)) {
    mutator.mark_observers_dirty(eval::CellNodeId{static_cast<std::uint16_t>(sheet_index), at.row, at.col}, sheet);
  }
}

// One table of the workbook and whether it is still to be computed.
struct OwedTable {
  std::size_t sheet_index = 0;
  DataTable table;
  bool owed = false;
};

// Whether `cells` holds a header or formula cell of `entry`'s table.
bool reads_any(const OwedTable& entry, const std::unordered_set<eval::CellNodeId, eval::CellNodeIdHash>& cells) {
  const MergeRange& ref = entry.table.ref;
  const auto sheet_id = static_cast<std::uint16_t>(entry.sheet_index);
  const auto held = [&](std::uint32_t row, std::uint32_t col) {
    return cells.count(eval::CellNodeId{sheet_id, row, col}) != 0U;
  };
  if (entry.table.two_dimensional && held(ref.first_row - 1U, ref.first_col - 1U)) {
    return true;
  }
  for (std::uint32_t col = ref.first_col; col <= ref.last_col; ++col) {
    if (held(ref.first_row - 1U, col)) {
      return true;
    }
  }
  for (std::uint32_t row = ref.first_row; row <= ref.last_row; ++row) {
    if (held(row, ref.first_col - 1U)) {
      return true;
    }
  }
  return false;
}

}  // namespace

Expected<void, Error> Workbook::check_add_data_table(std::size_t sheet_index, const MergeRange& ref,
                                                     DataTableInput row_input, DataTableInput col_input) const {
  RETURN_IF_ERROR(detail::check_sheet_in_range(sheet_index, sheets_.size()));
  if (!Sheet::coord_in_grid(ref.first_row, ref.first_col) || !Sheet::coord_in_grid(ref.last_row, ref.last_col)) {
    return make_error(FormulonErrorCode::kInvalidArgument, "ref outside grid");
  }
  for (const DataTableInput* input : {&row_input, &col_input}) {
    if (input->present && !Sheet::coord_in_grid(input->row, input->col)) {
      return make_error(FormulonErrorCode::kInvalidArgument, "spec input cells lie outside the grid");
    }
  }
  if (!row_input.present && !col_input.present) {
    return make_error(FormulonErrorCode::kDataTableInvalid, "spec needs has_row_input or has_column_input");
  }
  if (ref.first_row == 0U || ref.first_col == 0U) {
    return make_error(FormulonErrorCode::kDataTableInvalid, "ref needs a row above and a column left of it");
  }
  if (auto charged = ResourceBudget(kMaxDataTableCells, "data_table_cells").consume(cell_count(ref)); !charged) {
    return std::move(charged.error());
  }
  for (const DataTableInput* input : {&row_input, &col_input}) {
    if (input->present && contains(ref, input->row, input->col)) {
      return make_error(FormulonErrorCode::kDataTableInvalid, "spec input cell lies inside rect");
    }
  }
  for (const DataTable& other : sheets_[sheet_index].data_tables()) {
    if (intersects(other.ref, ref)) {
      return make_error(FormulonErrorCode::kDataTableInvalid, "ref overlaps another data table");
    }
  }
  // Excel refuses a selection (ref with its formula row and input column) meeting a table's header or data rows,
  // and a merge meeting the result cells; a merge only in the formula row or input column is accepted.
  const MergeRange selection{ref.first_row - 1U, ref.first_col - 1U, ref.last_row, ref.last_col};
  for (const TableMetadata& table : tables_) {
    std::optional<MergeRange> body = detail::table_rect_on_sheet(table, sheet_index);
    if (body && table.totals_row && body->last_row > body->first_row) {
      --body->last_row;
    }
    if (body && intersects(*body, selection)) {
      return make_error(FormulonErrorCode::kDataTableInvalid, "ref overlaps a table", "table=" + table.name);
    }
  }
  for (const MergeRange& merge : sheets_[sheet_index].merges()) {
    if (intersects(ref, merge)) {
      return make_error(FormulonErrorCode::kDataTableInvalid, "ref overlaps a merged range");
    }
  }
  return Expected<void, Error>::Ok();
}

Expected<void, Error> Workbook::add_data_table(std::size_t sheet_index, MergeRange ref, DataTableInput row_input,
                                               DataTableInput col_input) {
  ref = normalized(ref);
  RETURN_IF_ERROR(check_add_data_table(sheet_index, ref, row_input, col_input));

  if (intersects_array_or_spill(sheets_[sheet_index], ref)) {
    return make_error(FormulonErrorCode::kPreconditionFailed, "rect overlaps part of an array formula");
  }

  DataTable table;
  table.ref = ref;
  table.two_dimensional = row_input.present && col_input.present;
  // A two-variable table is stored as a row table, as the desktop app writes it.
  table.row_oriented = row_input.present;
  table.r1 = table.two_dimensional || table.row_oriented ? row_input : col_input;
  if (table.two_dimensional) {
    table.r2 = col_input;
  }
  table.r1.deleted = false;
  table.r2.deleted = false;
  table.always_calc = true;
  table.explicit_attrs = kDataTableExplicitDt2D | kDataTableExplicitDtr | kDataTableExplicitDel1 |
                         kDataTableExplicitDel2 | kDataTableExplicitCa;
  // The cells become table results (values only, no formulas) before the
  // table exists, so the write refusal does not apply to them.
  for (const utils::RectCoord at : utils::RectRange(ref.first_row, ref.first_col, ref.last_row, ref.last_col)) {
    put_cell_value(sheet_index, at.row, at.col, Value::number(0.0));
  }
  {
    std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
    sheets_[sheet_index].mutable_data_tables().push_back(table);
    mark_table_observers_dirty(engine_->locked_mutator(), sheet_index, sheets_[sheet_index], ref);
  }
  data_tables_pending_ = true;
  return Expected<void, Error>::Ok();
}

const DataTable* Workbook::data_table_at(std::size_t sheet_index, std::uint32_t row, std::uint32_t col) const noexcept {
  return sheet_index < sheets_.size() ? sheets_[sheet_index].data_table_covering(row, col) : nullptr;
}

Expected<void, Error> Workbook::remove_data_table(std::size_t sheet_index, std::uint32_t row, std::uint32_t col) {
  const DataTable* found = data_table_at(sheet_index, row, col);
  if (found == nullptr) {
    return make_error(FormulonErrorCode::kDataTableInvalid, "row and col do not address a data table",
                      "row=" + std::to_string(row) + " col=" + std::to_string(col));
  }
  const MergeRange ref = found->ref;
  {
    std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
    std::vector<DataTable>& tables = sheets_[sheet_index].mutable_data_tables();
    tables.erase(tables.begin() + (found - tables.data()));
    mark_table_observers_dirty(engine_->locked_mutator(), sheet_index, sheets_[sheet_index], ref);
  }
  for (const utils::RectCoord at : utils::RectRange(ref.first_row, ref.first_col, ref.last_row, ref.last_col)) {
    put_cell_value(sheet_index, at.row, at.col, Value::blank());
  }
  return Expected<void, Error>::Ok();
}

Expected<void, Error> Workbook::compute_data_tables(const eval::FunctionRegistry& registry) {
  data_tables_pending_ = false;
  // Copied: computing a table rewrites cells, never the table list.
  std::vector<OwedTable> tables;
  for (std::size_t sheet_index = 0; sheet_index < sheets_.size(); ++sheet_index) {
    for (const DataTable& table : sheets_[sheet_index].data_tables()) {
      tables.push_back(OwedTable{sheet_index, table, true});
    }
  }
  const auto settle = [&]() -> Expected<void, Error> {
    auto settled = engine_->recalc(*this, registry, CyclePass::kSkip);
    if (!settled) {
      return std::move(settled.error());
    }
    return Expected<void, Error>::Ok();
  };
  bool wrote = false;
  ResourceBudget passes(kMaxDataTableRecalcPasses, "data_table_passes");
  // A table computation is transient: cycle cells end at their pre-computation values.
  eval::RecalcEngine::LendCyclePriors priors(*engine_, *this);
  // A table computed before one it reads is owed again; as many rounds as tables settle any chain and bound a loop.
  bool owed = true;
  for (std::size_t round = 0; owed && round < tables.size(); ++round) {
    owed = false;
    for (OwedTable& entry : tables) {
      if (!entry.owed) {
        continue;
      }
      entry.owed = false;
      ASSIGN_OR_RETURN(TableResult result,
                       compute_table(*this, entry.sheet_index, entry.table, registry, passes, priors));
      if (!result.computed) {
        continue;
      }
      wrote = true;
      if (tables.size() > 1U) {
        // Leaves the results as the only changed cells.
        RETURN_IF_ERROR(settle());
      }
      bool moved = false;
      for (std::size_t k = 0; k < result.cells.size(); ++k) {
        const std::uint32_t row = entry.table.ref.first_row + static_cast<std::uint32_t>(k / result.cols);
        const std::uint32_t col = entry.table.ref.first_col + static_cast<std::uint32_t>(k % result.cols);
        const OwnedValue& v = result.cells[k];
        const Value next = v.is_text ? Value::text(v.text) : v.value;
        const Cell* cell = sheets_[entry.sheet_index].cell_at(row, col);
        moved = moved || cell == nullptr || !(cell->cached_value == next);
        if (v.is_text) {
          put_cell_text(entry.sheet_index, row, col, v.text);
        } else {
          put_cell_value(entry.sheet_index, row, col, v.value);
        }
      }
      if (!moved || tables.size() == 1U) {
        continue;
      }
      const std::unordered_set<eval::CellNodeId, eval::CellNodeIdHash> changed = engine_->changed_closure();
      for (OwedTable& other : tables) {
        if (&other != &entry && !other.owed && reads_any(other, changed)) {
          other.owed = true;
          owed = true;
        }
      }
    }
  }
  // One pass for the inputs' restored dependents and the cells reading results.
  return wrote ? settle() : Expected<void, Error>::Ok();
}

Expected<void, Error> Workbook::recalc_data_tables(const eval::FunctionRegistry& registry) {
  // A recalc or host callback on this thread may hold the engine mutex, so a nested pass is refused before locking.
  if (eval::detail::in_engine_reentry_scope()) {
    return eval::detail::make_recalc_reentry_error("Workbook::recalc_data_tables", "engine");
  }
  if (auto batch = edit_batch_error("recalc_data_tables")) {
    return *batch;
  }
  RETURN_IF_ERROR(check_room_for_calculation({"recalc_data_tables", false, CyclePass::kSkip}));
  const eval::RecalcEngine::HostFailureLog::Scope failures(this);
  const HostRecalcExit exit{*this};
  drain_host_results();
  return compute_data_tables(registry);
}

bool Workbook::has_data_tables() const {
  // A concurrent sheet removal moves `sheets_` under the engine mutex.
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  for (const Sheet& sheet : sheets_) {
    if (!sheet.data_tables().empty()) {
      return true;
    }
  }
  return false;
}

Expected<void, Error> Workbook::recalc_data_tables_after_pass(bool evaluated_any,
                                                              const eval::FunctionRegistry& registry) {
  if (!has_data_tables()) {
    data_tables_pending_ = false;
    return Expected<void, Error>::Ok();
  }
  if (calc_mode_ == CalcMode::kAutoNoTable) {
    data_tables_pending_ = true;
    return Expected<void, Error>::Ok();
  }
  if (!evaluated_any && !data_tables_pending_) {
    return Expected<void, Error>::Ok();
  }
  return compute_data_tables(registry);
}

}  // namespace formulon
