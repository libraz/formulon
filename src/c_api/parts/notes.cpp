//
// C ABI - sheet notes (legacy comments): reading and setting their text and visibility.

#include <cstddef>
#include <cstdint>
#include <utility>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "c_api/parts/struct_v1_sizes.h"
#include "sheet.h"
#include "threaded_comment.h"
#include "utils/error.h"
#include "workbook.h"

using formulon::c_api::parts::begin_record;
using formulon::c_api::parts::c_str_or_null;
using formulon::c_api::parts::cell_context;
using formulon::c_api::parts::check_cell_coord;
using formulon::c_api::parts::check_flag;
using formulon::c_api::parts::check_index;
using formulon::c_api::parts::check_record_size;
using formulon::c_api::parts::check_sheet;
using formulon::c_api::parts::check_sheet_cell;
using formulon::c_api::parts::check_utf8;
using formulon::c_api::parts::check_wb_pointers;
using formulon::c_api::parts::clear_last_error;
using formulon::c_api::parts::not_found;
using formulon::c_api::parts::null_argument;
using formulon::c_api::parts::SheetUse;
using formulon::c_api::parts::text_or_empty;

namespace {

void fill_comment(const formulon::CellComment& c, fm_comment_t* out) {
  out->row = c.row;
  out->col = c.col;
  out->author = c_str_or_null(c.author);
  out->text = c.text.c_str();
}

}  // namespace

extern "C" fm_status_t fm_sheet_get_comment(const fm_workbook_t* wb, std::size_t sheet_index, std::uint32_t row,
                                            std::uint32_t col, int32_t* out_present, fm_comment_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (out_present == nullptr) {
    return null_argument("out_present");
  }
  if (out == nullptr) {
    return null_argument("out");
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = begin_record(out); rc != 0) {
    return rc;
  }
  *out_present = 0;
  if (auto rc = check_cell_coord(row, col); rc != 0) {
    return rc;
  }
  for (const formulon::CellComment& c : wb->workbook().sheet(sheet_index).comments()) {
    if (c.row == row && c.col == col) {
      fill_comment(c, out);
      *out_present = 1;
      return 0;
    }
  }
  return 0;
}

extern "C" fm_status_t fm_sheet_get_comment_count(const fm_workbook_t* wb, std::size_t sheet_index,
                                                  std::size_t* out_count) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_count}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  *out_count = wb->workbook().sheet(sheet_index).comments().size();
  return 0;
}

extern "C" fm_status_t fm_sheet_get_comment_at(const fm_workbook_t* wb, std::size_t sheet_index, std::size_t index,
                                               fm_comment_t* out) {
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
  const auto& comments = wb->workbook().sheet(sheet_index).comments();
  if (auto rc = check_index(index, comments.size(), "index"); rc != 0) {
    return rc;
  }
  const formulon::CellComment& c = comments[index];
  fill_comment(c, out);
  return 0;
}

namespace {

const formulon::CellComment* FindNote(const fm_workbook_t* wb, std::size_t sheet_index, std::uint32_t row,
                                      std::uint32_t col) {
  for (const formulon::CellComment& c : wb->workbook().sheet(sheet_index).comments()) {
    if (c.row == row && c.col == col) {
      return &c;
    }
  }
  return nullptr;
}

formulon::CellComment* FindNote(fm_workbook_t* wb, std::size_t sheet_index, std::uint32_t row, std::uint32_t col) {
  return const_cast<formulon::CellComment*>(FindNote(static_cast<const fm_workbook_t*>(wb), sheet_index, row, col));
}

}  // namespace

extern "C" fm_status_t fm_sheet_set_comment(fm_workbook_t* wb, std::size_t sheet_index, std::uint32_t row,
                                            std::uint32_t col, const fm_comment_t* comment) {
  clear_last_error();
  if (comment != nullptr) {
    if (auto rc = check_record_size(*comment); rc != 0) {
      return rc;
    }
  }
  if (auto rc = check_sheet_cell(wb, sheet_index, SheetUse::kWorksheet, row, col); rc != 0) {
    return rc;
  }
  auto& list = wb->workbook().sheet(sheet_index).mutable_comments();
  formulon::CellComment* existing = FindNote(wb, sheet_index, row, col);
  if (comment == nullptr) {
    if (existing != nullptr) {
      wb->workbook().sheet(sheet_index).keep_used_rows();
      list.erase(list.begin() + (existing - list.data()));
    }
    return 0;
  }
  if (auto rc = check_utf8({comment->author, comment->text}); rc != 0) {
    return rc;
  }
  // A cell holds a note or a threaded comment, never both.
  for (const formulon::ThreadedComment& thread : wb->workbook().sheet(sheet_index).threaded_comments()) {
    if (thread.parent_id.empty() && thread.row == row && thread.col == col) {
      return formulon::c_api::parts::set_last_error(formulon::make_error(
          formulon::FormulonErrorCode::kAlreadyExists, "cell already has a threaded comment", thread.id));
    }
  }
  formulon::CellComment c;
  c.row = row;
  c.col = col;
  c.author = text_or_empty(comment->author);
  c.text = text_or_empty(comment->text);
  if (existing != nullptr) {
    c.uid = std::move(existing->uid);
    c.visible = existing->visible;
    c.has_box = existing->has_box;
    c.box = existing->box;
    c.vml_shape = std::move(existing->vml_shape);
    *existing = std::move(c);
  } else {
    list.push_back(std::move(c));
  }
  return 0;
}

extern "C" fm_status_t fm_sheet_get_comment_visible(const fm_workbook_t* wb, std::size_t sheet_index, std::uint32_t row,
                                                    std::uint32_t col, std::int32_t* out_present,
                                                    std::int32_t* out_visible) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_present, out_visible}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet_cell(wb, sheet_index, SheetUse::kWorksheet, row, col); rc != 0) {
    return rc;
  }
  *out_present = 0;
  *out_visible = 0;
  const formulon::CellComment* note = FindNote(wb, sheet_index, row, col);
  if (note == nullptr) {
    return 0;
  }
  *out_present = 1;
  *out_visible = note->visible ? 1 : 0;
  return 0;
}

extern "C" fm_status_t fm_sheet_set_comment_visible(fm_workbook_t* wb, std::size_t sheet_index, std::uint32_t row,
                                                    std::uint32_t col, std::int32_t visible) {
  clear_last_error();
  if (auto rc = check_sheet_cell(wb, sheet_index, SheetUse::kWorksheet, row, col); rc != 0) {
    return rc;
  }
  if (auto rc = check_flag(visible, "visible"); rc != 0) {
    return rc;
  }
  formulon::CellComment* note = FindNote(wb, sheet_index, row, col);
  if (note == nullptr) {
    return not_found("no comment at cell", cell_context(row, col));
  }
  note->visible = visible != 0;
  return 0;
}
