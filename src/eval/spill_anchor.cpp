//
// Implementation of the shared spill-anchor projection. See
// `spill_anchor.h` for the error contract.

#include "eval/spill_anchor.h"

#include <cstddef>
#include <cstdint>
#include <vector>

#include "eval/array_alloc.h"
#include "eval/eval_context.h"
#include "sheet.h"
#include "workbook.h"

namespace formulon {
namespace eval {

ErrorCode spill_read_failure_code(const Sheet& sheet, std::uint32_t row, std::uint32_t col) {
  return sheet.blocked_spill_footprint_at(row, col).has_value() ? ErrorCode::Spill : ErrorCode::Ref;
}

bool read_spill_at_anchor(std::string_view sheet, std::uint32_t row, std::uint32_t col, Arena& arena,
                          const FunctionRegistry& registry, const EvalContext& ctx, std::vector<Value>& cells,
                          std::uint32_t* rows, std::uint32_t* cols, ErrorCode* err) {
  const Sheet* target = ctx.current_sheet();
  if (target == nullptr) {
    *err = ErrorCode::Name;
    return false;
  }
  if (!sheet.empty()) {
    const Workbook* wb = ctx.workbook();
    target = wb == nullptr ? nullptr : wb->sheet_by_name(sheet);
  }
  if (target == nullptr || !Sheet::coord_in_grid(row, col)) {
    *err = ErrorCode::Ref;
    return false;
  }
  // Copied out under the sheet lock: the cells outlive the region, so Text
  // payloads are re-homed into `arena` before the lock is released.
  if (!ctx.read_spill_region(*target, row, col, arena, registry, cells, rows, cols)) {
    *err = spill_read_failure_code(*target, row, col);
    return false;
  }
  return true;
}

ArrayValue* project_spill_at_anchor(std::string_view sheet, std::uint32_t row, std::uint32_t col, Arena& arena,
                                    const FunctionRegistry& registry, const EvalContext& ctx, ErrorCode* out_err) {
  std::vector<Value> cells;
  std::uint32_t rows = 0;
  std::uint32_t cols = 0;
  if (!read_spill_at_anchor(sheet, row, col, arena, registry, ctx, cells, &rows, &cols, out_err)) {
    return nullptr;
  }
  ArrayValue* arr = array_from_values(rows, cols, cells.data(), cells.size(), arena);
  if (arr == nullptr) {
    *out_err = ErrorCode::Num;
    return nullptr;
  }
  return arr;
}

}  // namespace eval
}  // namespace formulon
