//
// Cell and range style entry points of `Workbook`: per-cell XF writes and the rectangle style reads, remaps,
// snapshots and restores, each checking its sheet and range first.

#include <cstddef>
#include <cstdint>
#include <mutex>
#include <string>
#include <utility>
#include <vector>

#include "cell_run_fonts.h"
#include "eval/recalc_engine.h"
#include "row_cells.h"
#include "sheet.h"
#include "sheet_index_error.h"
#include "style_region.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/index_sort.h"
#include "utils/status_macros.h"
#include "workbook.h"
#include "workbook_internal.h"

namespace formulon {
namespace {
using detail::check_cell_target;
}  // namespace

Expected<void, Error> Workbook::set_cell_xf_index(std::size_t sheet_index, std::uint32_t row, std::uint32_t col,
                                                  std::uint32_t xf_index) {
  RETURN_IF_ERROR(check_cell_target(sheet_index, sheets_.size(), row, col));
  // A style write can grow the sheet's sparse row store, so serialize it
  // with recalc just like all other workbook-level cell mutations. The
  // sheet-level setter deliberately bypasses literal-write spill invalidation
  // so formatting a live spill phantom preserves the dynamic array.
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  set_cell_xf_index_locked(sheet_index, row, col, xf_index);
  return Expected<void, Error>::Ok();
}

void Workbook::set_cell_xf_index_locked(std::size_t sheet_index, std::uint32_t row, std::uint32_t col,
                                        std::uint32_t xf_index) {
  const CellRunFontEdit runs(sheets_[sheet_index], styles_, StyleRect{row, col, row, col});
  sheets_[sheet_index].set_cell_xf_index(row, col, xf_index);
  runs.apply(excel_profile_.locale);
}

Expected<void, Error> Workbook::clear_cell_xf_index(std::size_t sheet_index, std::uint32_t row, std::uint32_t col) {
  RETURN_IF_ERROR(check_cell_target(sheet_index, sheets_.size(), row, col));
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  const CellRunFontEdit runs(sheets_[sheet_index], styles_, StyleRect{row, col, row, col});
  sheets_[sheet_index].clear_cell_xf_index(row, col);
  runs.apply(excel_profile_.locale);
  return Expected<void, Error>::Ok();
}

namespace {

Expected<void, Error> check_style_rect(std::size_t sheet_index, std::size_t sheet_count, const StyleRect& rect) {
  RETURN_IF_ERROR(check_cell_target(sheet_index, sheet_count, rect.last_row, rect.last_col));
  if (rect.first_row > rect.last_row || rect.first_col > rect.last_col) {
    return make_error(FormulonErrorCode::kInvalidArgument, "range is inverted");
  }
  return Expected<void, Error>::Ok();
}

}  // namespace

Expected<std::vector<std::uint32_t>, Error> Workbook::range_style_bases(std::size_t sheet_index, const StyleRect& rect,
                                                                        std::vector<StyleCell> excluded) const {
  RETURN_IF_ERROR(check_style_rect(sheet_index, sheets_.size(), rect));
  return formulon::range_style_bases(sheets_[sheet_index], rect, std::move(excluded));
}

Expected<std::size_t, Error> Workbook::count_cell_xf_indices(std::size_t sheet_index, const StyleRect& rect) const {
  RETURN_IF_ERROR(check_style_rect(sheet_index, sheets_.size(), rect));
  return formulon::count_cell_xf_indices(sheets_[sheet_index], rect);
}

Expected<std::size_t, Error> Workbook::copy_cell_xf_indices(std::size_t sheet_index, const StyleRect& rect,
                                                            StyleCellXf* out, std::size_t capacity) const {
  RETURN_IF_ERROR(check_style_rect(sheet_index, sheets_.size(), rect));
  return formulon::copy_cell_xf_indices(sheets_[sheet_index], rect, out, capacity);
}

Expected<std::vector<StyleCell>, Error> Workbook::show_phonetic_cells(std::size_t sheet_index,
                                                                      const StyleRect& rect) const {
  RETURN_IF_ERROR(check_style_rect(sheet_index, sheets_.size(), rect));
  return formulon::show_phonetic_cells(sheets_[sheet_index], rect);
}

Expected<void, Error> Workbook::remap_range_style(std::size_t sheet_index, const StyleRect& rect,
                                                  std::vector<XfRemap> map) {
  RETURN_IF_ERROR(check_style_rect(sheet_index, sheets_.size(), rect));
  sort_by_index(map, [](const XfRemap& lhs, const XfRemap& rhs) { return lhs.from < rhs.from; });
  for (std::size_t i = 0; i < map.size(); ++i) {
    if (map[i].to >= styles_.cell_xfs.size()) {
      return make_error(FormulonErrorCode::kIndexOutOfRange, "to_xf out of range",
                        "to_xf=" + std::to_string(map[i].to) + " count=" + std::to_string(styles_.cell_xfs.size()));
    }
    if (i > 0U && map[i - 1U].from == map[i].from) {
      return make_error(FormulonErrorCode::kInvalidArgument, "pairs holds a repeated from_xf",
                        "from_xf=" + std::to_string(map[i].from));
    }
  }
  XfMap table;
  table.pairs = map.data();
  table.count = map.size();
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  const CellRunFontEdit runs(sheets_[sheet_index], styles_, rect);
  RETURN_IF_ERROR(formulon::remap_range_style(sheets_[sheet_index], rect, table));
  runs.apply(excel_profile_.locale);
  return Expected<void, Error>::Ok();
}

Expected<void, Error> Workbook::set_range_xf_index(std::size_t sheet_index, const StyleRect& rect,
                                                   std::uint32_t xf_index) {
  RETURN_IF_ERROR(check_style_rect(sheet_index, sheets_.size(), rect));
  if (xf_index >= styles_.cell_xfs.size()) {
    return make_error(FormulonErrorCode::kIndexOutOfRange, "xf_index out of range",
                      "xf_index=" + std::to_string(xf_index) + " count=" + std::to_string(styles_.cell_xfs.size()));
  }
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  const CellRunFontEdit runs(sheets_[sheet_index], styles_, rect);
  RETURN_IF_ERROR(formulon::set_range_xf_index(sheets_[sheet_index], rect, xf_index));
  runs.apply(excel_profile_.locale);
  return Expected<void, Error>::Ok();
}

Expected<std::vector<std::uint8_t>, Error> Workbook::snapshot_range_style(std::size_t sheet_index,
                                                                          const StyleRect& rect) const {
  RETURN_IF_ERROR(check_style_rect(sheet_index, sheets_.size(), rect));
  return formulon::snapshot_range_style(sheets_[sheet_index], rect);
}

Expected<void, Error> Workbook::restore_range_style(std::size_t sheet_index, const std::uint8_t* bytes,
                                                    std::size_t len) {
  if (sheet_index >= sheets_.size()) {
    return sheet_index_out_of_range(sheet_index, sheets_.size());
  }
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  return formulon::restore_range_style(sheets_[sheet_index], bytes, len, styles_.cell_xfs.size());
}

}  // namespace formulon
