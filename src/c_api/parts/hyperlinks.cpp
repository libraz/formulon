//
// C ABI - sheet hyperlinks: reading, adding, inserting and removing them.

#include <cstddef>
#include <cstdint>
#include <string>
#include <utility>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "c_api/parts/struct_v1_sizes.h"
#include "sheet.h"
#include "utils/status_macros.h"
#include "workbook.h"

using formulon::c_api::parts::begin_counted_edit;
using formulon::c_api::parts::c_str_or_null;
using formulon::c_api::parts::check_cell_coord;
using formulon::c_api::parts::check_index;
using formulon::c_api::parts::check_record_size;
using formulon::c_api::parts::check_sheet;
using formulon::c_api::parts::check_sheet_area;
using formulon::c_api::parts::check_sheet_rect;
using formulon::c_api::parts::check_utf8;
using formulon::c_api::parts::check_wb_pointers;
using formulon::c_api::parts::clear_last_error;
using formulon::c_api::parts::finish_counted_edit;
using formulon::c_api::parts::finish_status;
using formulon::c_api::parts::invalid_argument;
using formulon::c_api::parts::member_path;
using formulon::c_api::parts::not_found;
using formulon::c_api::parts::null_argument;
using formulon::c_api::parts::reset_record;
using formulon::c_api::parts::set_last_error;
using formulon::c_api::parts::SheetUse;
using formulon::c_api::parts::text_or_empty;
using formulon::c_api::parts::to_merge_range;

namespace {

template <typename GetItems>
fm_status_t remove_sheet_item_at(fm_workbook_t* wb, std::size_t sheet_index, std::size_t index, GetItems get_items) {
  auto& list = get_items(wb->workbook().sheet(sheet_index));
  if (auto rc = check_index(index, list.size(), "index"); rc != 0) {
    return rc;
  }
  list.erase(list.begin() + static_cast<std::ptrdiff_t>(index));
  return 0;
}

/// Validates a hyperlink record (rect inside the grid, utf8 strings) and converts it to the model type. `path` is
/// the record's C path.
fm_status_t convert_hyperlink(const fm_hyperlink_t& hl, const std::string& path, formulon::Hyperlink* out) {
  if (auto rc = check_utf8({hl.target, hl.location, hl.display, hl.tooltip}); rc != 0) {
    return rc;
  }
  if (hl.target != nullptr && hl.target[0] == '\0') {
    return invalid_argument((member_path(path, "target") + " must not be empty").c_str());
  }
  if (hl.location != nullptr && hl.location[0] == '\0') {
    return invalid_argument((member_path(path, "location") + " must not be empty").c_str());
  }
  if (auto rc = check_sheet_rect(hl.rect, member_path(path, "rect")); rc != 0) {
    return rc;
  }
  out->row = hl.rect.first_row;
  out->col = hl.rect.first_col;
  out->last_row = hl.rect.last_row;
  out->last_col = hl.rect.last_col;
  out->target = text_or_empty(hl.target);
  out->location = text_or_empty(hl.location);
  out->display = text_or_empty(hl.display);
  out->tooltip = text_or_empty(hl.tooltip);
  // rid stays empty; the writer mints a fresh rIdN on save.
  return 0;
}

void fill_hyperlink(const formulon::Hyperlink& h, fm_hyperlink_t* out) {
  out->rect = fm_cell_rect_t{h.row, h.col, h.last_row, h.last_col};
  out->target = c_str_or_null(h.target);
  out->location = c_str_or_null(h.location);
  out->display = c_str_or_null(h.display);
  out->tooltip = c_str_or_null(h.tooltip);
}

}  // namespace

// The checks the hyperlink writers share, in order: `wb`, `hl`, the
// worksheet, the record size, then the record's conversion into `*link`.
static fm_status_t prepare_hyperlink(fm_workbook_t* wb, std::size_t sheet_index, const fm_hyperlink_t* hl,
                                     formulon::Hyperlink* link) {
  if (wb == nullptr) {
    return null_argument("wb");
  }
  if (hl == nullptr) {
    return null_argument("hl");
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*hl); rc != 0) {
    return rc;
  }
  return convert_hyperlink(*hl, "hl", link);
}

static fm_status_t apply_set_hyperlink(fm_workbook_t* wb, std::size_t sheet_index, formulon::Hyperlink link) {
  return finish_status(wb->workbook().set_hyperlink(sheet_index, std::move(link)));
}

extern "C" fm_status_t fm_sheet_set_hyperlink(fm_workbook_t* wb, std::size_t sheet_index, const fm_hyperlink_t* hl) {
  clear_last_error();
  formulon::Hyperlink link;
  if (auto rc = prepare_hyperlink(wb, sheet_index, hl, &link); rc != 0) {
    return rc;
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied = apply_set_hyperlink(wb, sheet_index, std::move(link));
  return finish_counted_edit(wb, applied, {1U, true});
}

extern "C" fm_status_t fm_sheet_insert_hyperlink_at(fm_workbook_t* wb, std::size_t sheet_index, std::size_t index,
                                                    const fm_hyperlink_t* hl) {
  clear_last_error();
  formulon::Hyperlink link;
  if (auto rc = prepare_hyperlink(wb, sheet_index, hl, &link); rc != 0) {
    return rc;
  }
  auto& hls = wb->workbook().sheet(sheet_index).mutable_hyperlinks();
  // `index == count` appends; the refusal reports the real count.
  if (index > hls.size()) {
    return check_index(index, hls.size(), "index");
  }
  hls.insert(hls.begin() + static_cast<std::ptrdiff_t>(index), std::move(link));
  return 0;
}

extern "C" fm_status_t fm_sheet_remove_hyperlink(fm_workbook_t* wb, std::size_t sheet_index,
                                                 const fm_cell_rect_t* range) {
  clear_last_error();
  if (wb == nullptr) {
    return null_argument("wb");
  }
  if (range == nullptr) {
    return null_argument("range");
  }
  if (auto rc = check_sheet_area(wb, sheet_index, SheetUse::kWorksheet, *range, "range"); rc != 0) {
    return rc;
  }
  ASSIGN_OR_RETURN_WITH(
      auto removed, wb->workbook().remove_hyperlinks_intersecting(sheet_index, to_merge_range(*range)), set_last_error);
  if (removed == 0U) {
    return not_found("no hyperlink intersects that range");
  }
  return 0;
}

extern "C" fm_status_t fm_sheet_remove_hyperlink_at(fm_workbook_t* wb, std::size_t sheet_index, std::size_t index) {
  clear_last_error();
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  return remove_sheet_item_at(wb, sheet_index, index,
                              [](formulon::Sheet& s) -> decltype(auto) { return s.mutable_hyperlinks(); });
}

static fm_status_t apply_clear_hyperlinks(fm_workbook_t* wb, std::size_t sheet_index) {
  return finish_status(wb->workbook().clear_hyperlinks(sheet_index));
}

extern "C" fm_status_t fm_sheet_clear_hyperlinks(fm_workbook_t* wb, std::size_t sheet_index) {
  clear_last_error();
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied = apply_clear_hyperlinks(wb, sheet_index);
  return finish_counted_edit(wb, applied, {1U, false});
}

extern "C" fm_status_t fm_sheet_get_hyperlink_at(const fm_workbook_t* wb, std::size_t sheet_index, std::size_t index,
                                                 fm_hyperlink_t* out) {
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
  if (auto rc = check_record_size(*out); rc != 0) {
    return rc;
  }
  const auto& hls = wb->workbook().sheet(sheet_index).hyperlinks();
  if (auto rc = check_index(index, hls.size(), "index"); rc != 0) {
    return rc;
  }
  fill_hyperlink(hls[index], out);
  return 0;
}

extern "C" fm_status_t fm_sheet_get_hyperlink(const fm_workbook_t* wb, std::size_t sheet_index, std::uint32_t row,
                                              std::uint32_t col, std::int32_t* out_present, fm_hyperlink_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (out_present == nullptr || out == nullptr) {
    return null_argument(out_present == nullptr ? "out_present" : "out");
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*out); rc != 0) {
    return rc;
  }
  if (auto rc = check_cell_coord(row, col); rc != 0) {
    return rc;
  }
  *out_present = 0;
  reset_record(out);
  if (const formulon::Hyperlink* link = wb->workbook().sheet(sheet_index).hyperlink_at(row, col)) {
    *out_present = 1;
    fill_hyperlink(*link, out);
  }
  return 0;
}

extern "C" fm_status_t fm_sheet_get_hyperlink_count(const fm_workbook_t* wb, std::size_t sheet_index,
                                                    std::size_t* out_count) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_count}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  *out_count = wb->workbook().sheet(sheet_index).hyperlinks().size();
  return 0;
}
