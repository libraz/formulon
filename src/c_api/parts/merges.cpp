//
// C ABI - sheet merged ranges: reading, adding and removing them.

#include <cstddef>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "sheet.h"
#include "utils/error.h"
#include "workbook.h"

using formulon::c_api::parts::begin_counted_edit;
using formulon::c_api::parts::check_index;
using formulon::c_api::parts::check_sheet;
using formulon::c_api::parts::check_sheet_area;
using formulon::c_api::parts::check_wb_pointers;
using formulon::c_api::parts::clear_last_error;
using formulon::c_api::parts::finish_counted_edit;
using formulon::c_api::parts::finish_status;
using formulon::c_api::parts::not_found;
using formulon::c_api::parts::null_argument;
using formulon::c_api::parts::SheetUse;
using formulon::c_api::parts::to_cell_rect;
using formulon::c_api::parts::to_merge_range;

static fm_status_t apply_add_merge(fm_workbook_t* wb, std::size_t sheet_index, const formulon::MergeRange& range,
                                   fm_cell_rect_t* out_merge) {
  if (auto rc = finish_status(wb->workbook().add_merge(sheet_index, range)); rc != 0) {
    return rc;
  }
  if (out_merge != nullptr) {
    *out_merge = to_cell_rect(range);
  }
  return 0;
}

extern "C" fm_status_t fm_sheet_add_merge(fm_workbook_t* wb, std::size_t sheet_index, const fm_cell_rect_t* merge,
                                          fm_cell_rect_t* out_merge) {
  clear_last_error();
  if (out_merge != nullptr) {
    *out_merge = fm_cell_rect_t{};
  }
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (merge == nullptr) {
    return null_argument("merge");
  }
  if (auto rc = check_sheet_area(wb, sheet_index, SheetUse::kWorksheet, *merge, "merge"); rc != 0) {
    return rc;
  }
  const formulon::MergeRange range = to_merge_range(*merge);
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied = apply_add_merge(wb, sheet_index, range, out_merge);
  return finish_counted_edit(wb, applied, {1U, false});
}

extern "C" fm_status_t fm_sheet_remove_merge(fm_workbook_t* wb, std::size_t sheet_index, const fm_cell_rect_t* range) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (range == nullptr) {
    return null_argument("range");
  }
  if (auto rc = check_sheet_area(wb, sheet_index, SheetUse::kWorksheet, *range, "range"); rc != 0) {
    return rc;
  }
  const formulon::MergeRange target = to_merge_range(*range);
  if (auto checked = wb->workbook().check_remove_merges_intersecting(sheet_index, target); !checked) {
    if (checked.error().code == formulon::FormulonErrorCode::kNotFound) {
      return not_found("no merged range intersects that range");
    }
    return finish_status(checked);
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied = finish_status(wb->workbook().remove_merges_intersecting(sheet_index, target));
  return finish_counted_edit(wb, applied, {1U, true});
}

extern "C" fm_status_t fm_sheet_remove_merge_at(fm_workbook_t* wb, std::size_t sheet_index, std::size_t index) {
  clear_last_error();
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_index(index, wb->workbook().sheet(sheet_index).merges().size(), "index"); rc != 0) {
    return rc;
  }
  if (auto rc = finish_status(wb->workbook().check_remove_merge_at(sheet_index, index)); rc != 0) {
    return rc;
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied = finish_status(wb->workbook().remove_merge_at(sheet_index, index));
  return finish_counted_edit(wb, applied, {1U, true});
}

extern "C" fm_status_t fm_sheet_clear_merges(fm_workbook_t* wb, std::size_t sheet_index) {
  clear_last_error();
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  const auto settle = wb->workbook().sheet(sheet_index).merges().empty() ? formulon::EditSettle::kNever
                                                                         : formulon::EditSettle::kWhenCounting;
  if (const fm_status_t gate = begin_counted_edit(wb, settle); gate != 0) {
    return gate;
  }
  const fm_status_t applied = finish_status(wb->workbook().clear_merges(sheet_index));
  return finish_counted_edit(wb, applied, {1U, true});
}

extern "C" fm_status_t fm_sheet_get_merge_at(const fm_workbook_t* wb, std::size_t sheet_index, std::size_t index,
                                             fm_cell_rect_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (out == nullptr) {
    return null_argument("out");
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  const auto& merges = wb->workbook().sheet(sheet_index).merges();
  if (auto rc = check_index(index, merges.size(), "index"); rc != 0) {
    return rc;
  }
  const formulon::MergeRange& m = merges[index];
  *out = to_cell_rect(m);
  return 0;
}

extern "C" fm_status_t fm_sheet_get_merge_count(const fm_workbook_t* wb, std::size_t sheet_index,
                                                std::size_t* out_count) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_count}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  *out_count = wb->workbook().sheet(sheet_index).merges().size();
  return 0;
}

extern "C" fm_status_t fm_sheet_get_merges_in_range(const fm_workbook_t* wb, std::size_t sheet_index,
                                                    const fm_cell_rect_t* range, fm_cell_rect_t* out,
                                                    std::size_t capacity, std::size_t* out_count) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {range, out_count}); rc != 0) {
    return rc;
  }
  if (out == nullptr && capacity > 0U) {
    return null_argument();
  }
  if (auto rc = check_sheet_area(wb, sheet_index, SheetUse::kWorksheetOrChartsheet, *range, "range"); rc != 0) {
    return rc;
  }
  const formulon::MergeRange query = to_merge_range(*range);
  std::size_t count = 0;
  for (const formulon::MergeRange& m : wb->workbook().sheet(sheet_index).merges()) {
    if (m.last_row < query.first_row || m.first_row > query.last_row || m.last_col < query.first_col ||
        m.first_col > query.last_col) {
      continue;
    }
    if (count < capacity) {
      out[count] = to_cell_rect(m);
    }
    ++count;
  }
  *out_count = count;
  return 0;
}
