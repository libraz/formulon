//
// C ABI - sheet UI surface: hyperlinks, merges, comments and data
// validations.

#include <algorithm>
#include <array>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <utility>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "c_api/parts/enum_map.h"
#include "c_api/parts/struct_v1_sizes.h"
#include "sheet.h"
#include "threaded_comment.h"
#include "utils/error.h"
#include "utils/status_macros.h"
#include "workbook.h"

using formulon::c_api::parts::begin_counted_edit;
using formulon::c_api::parts::begin_record;
using formulon::c_api::parts::c_str_or_null;
using formulon::c_api::parts::cell_context;
using formulon::c_api::parts::check_cell_coord;
using formulon::c_api::parts::check_index;
using formulon::c_api::parts::check_record_size;
using formulon::c_api::parts::check_sheet;
using formulon::c_api::parts::check_sheet_area;
using formulon::c_api::parts::check_sheet_cell;
using formulon::c_api::parts::check_sheet_rect;
using formulon::c_api::parts::check_stored_formula;
using formulon::c_api::parts::check_utf8;
using formulon::c_api::parts::check_wb_pointers;
using formulon::c_api::parts::clear_last_error;
using formulon::c_api::parts::display_formula_text;
using formulon::c_api::parts::finish_counted_edit;
using formulon::c_api::parts::finish_status;
using formulon::c_api::parts::fresh_read_scratch;
using formulon::c_api::parts::ingest_entered_formula;
using formulon::c_api::parts::invalid_argument;
using formulon::c_api::parts::member_path;
using formulon::c_api::parts::merge_ranges_from_c;
using formulon::c_api::parts::not_found;
using formulon::c_api::parts::null_argument;
using formulon::c_api::parts::null_field;
using formulon::c_api::parts::publish_scratch;
using formulon::c_api::parts::quoted_context;
using formulon::c_api::parts::reset_record;
using formulon::c_api::parts::set_last_error;
using formulon::c_api::parts::SheetUse;
using formulon::c_api::parts::store_cstr;
using formulon::c_api::parts::text_or_empty;
using formulon::c_api::parts::to_cell_rect;
using formulon::c_api::parts::to_merge_range;
using formulon::c_api::parts::tristate_of;
using formulon::c_api::parts::validate;
using formulon::c_api::parts::validation_operator_from_c;
using formulon::c_api::parts::validation_operator_to_c;
using formulon::c_api::parts::with_formula_prefix;

namespace {

using SheetItemSize = std::size_t (*)(const formulon::Sheet& sheet);

// Shared body of the `fm_sheet_get_*_count` getters.
fm_status_t sheet_item_count(const fm_workbook_t* wb, std::size_t sheet_index, std::size_t* out_count,
                             SheetItemSize size_of) {
  if (out_count == nullptr) {
    return null_argument("out_count");
  }
  *out_count = size_of(wb->workbook().sheet(sheet_index));
  return 0;
}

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

void fill_comment(const formulon::CellComment& c, fm_comment_t* out) {
  out->row = c.row;
  out->col = c.col;
  out->author = c_str_or_null(c.author);
  out->text = c.text.c_str();
}

/// DEFAULT resolves to true, Excel's default for every tristate in this file's records.
bool tristate_to_bool(std::int32_t value) {
  return value != FM_TRISTATE_FALSE;
}

}  // namespace

// ---------------------------------------------------------------------------
// Hyperlinks
// ---------------------------------------------------------------------------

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
  return sheet_item_count(wb, sheet_index, out_count, [](const formulon::Sheet& s) { return s.hyperlinks().size(); });
}

// ---------------------------------------------------------------------------
// Merges
// ---------------------------------------------------------------------------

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
  return sheet_item_count(wb, sheet_index, out_count, [](const formulon::Sheet& s) { return s.merges().size(); });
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

// ---------------------------------------------------------------------------
// Comments
// ---------------------------------------------------------------------------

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
  return sheet_item_count(wb, sheet_index, out_count, [](const formulon::Sheet& s) { return s.comments().size(); });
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
  formulon::CellComment* note = FindNote(wb, sheet_index, row, col);
  if (note == nullptr) {
    return not_found("no comment at cell", cell_context(row, col));
  }
  note->visible = visible != 0;
  return 0;
}

// ---------------------------------------------------------------------------
// Validations
// ---------------------------------------------------------------------------

// `fm_cell_rect_t` and `formulon::MergeRange` must remain layout-compatible
// so `fm_sheet_get_validation_at` can hand out the engine-side
// `std::vector<MergeRange>::data()` directly via `reinterpret_cast`. Both
// types are POD with four `uint32_t` fields in identical order; the static
// asserts below pin that contract so any future change to either struct
// trips a compile-time error.
static_assert(sizeof(fm_cell_rect_t) == sizeof(formulon::MergeRange),
              "fm_cell_rect_t / MergeRange size mismatch breaks validation getter");
static_assert(alignof(fm_cell_rect_t) == alignof(formulon::MergeRange),
              "fm_cell_rect_t / MergeRange alignment mismatch breaks validation getter");
static_assert(offsetof(fm_cell_rect_t, first_row) == offsetof(formulon::MergeRange, first_row),
              "cell rect field first_row layout mismatch");
static_assert(offsetof(fm_cell_rect_t, first_col) == offsetof(formulon::MergeRange, first_col),
              "cell rect field first_col layout mismatch");
static_assert(offsetof(fm_cell_rect_t, last_row) == offsetof(formulon::MergeRange, last_row),
              "cell rect field last_row layout mismatch");
static_assert(offsetof(fm_cell_rect_t, last_col) == offsetof(formulon::MergeRange, last_col),
              "cell rect field last_col layout mismatch");

extern "C" fm_status_t fm_sheet_get_validation_count(const fm_workbook_t* wb, std::size_t sheet_index,
                                                     std::size_t* out_count) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_count}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  return sheet_item_count(wb, sheet_index, out_count, [](const formulon::Sheet& s) { return s.validations().size(); });
}

namespace {

/// Writes validation `index` of `sheet_index` into `out`; its strings live in the read scratch.
void fill_validation(const fm_workbook_t* wb, std::size_t sheet_index, std::size_t index, fm_data_validation_t* out) {
  const formulon::Workbook& book = wb->workbook();
  const formulon::DataValidation& v = book.sheet(sheet_index).validations()[index];
  // Ranges are layout-compatible (see static_asserts above), so we hand
  // out the engine-side vector buffer directly. The lifetime contract
  // documented in the header (valid until the next mutation that
  // touches the validation list) follows naturally from
  // `std::vector::data()` invalidation rules.
  out->ranges = v.ranges.empty() ? nullptr : reinterpret_cast<const fm_cell_rect_t*>(v.ranges.data());
  out->range_count = static_cast<std::uint32_t>(v.ranges.size());
  out->type = v.type;
  out->op = validation_operator_to_c(v.op);
  out->error_style = v.error_style;
  out->allow_blank = tristate_of(v.allow_blank);
  out->show_input_message = tristate_of(v.show_input_message);
  out->show_error_message = tristate_of(v.show_error_message);
  out->show_in_cell_dropdown = tristate_of(v.show_dropdown);
  formulon::c_api::parts::TextStore& store = fresh_read_scratch(wb);
  out->id =
      store_cstr(store, formulon::c_api::parts::format_runtime_id(book.validation_runtime_id(sheet_index, index)));
  out->formula1 = nullptr;
  out->formula2 = nullptr;
  if (!v.formula1.empty()) {
    out->formula1 = store_cstr(store, with_formula_prefix(display_formula_text(book, v.formula1, {})));
  }
  if (!v.formula2.empty()) {
    out->formula2 = store_cstr(store, with_formula_prefix(display_formula_text(book, v.formula2, {})));
  }
  out->error_title = c_str_or_null(v.error_title);
  out->error_message = c_str_or_null(v.error_message);
  out->prompt_title = c_str_or_null(v.prompt_title);
  out->prompt_message = c_str_or_null(v.prompt_message);
}

/// Position of the validation with id text `id` on `sheet_index`; nullopt when the text names none.
std::optional<std::size_t> locate_validation(const fm_workbook_t* wb, std::size_t sheet_index, const char* id) {
  std::uint32_t runtime_id = 0;
  if (!formulon::c_api::parts::parse_runtime_id(id, &runtime_id)) {
    return std::nullopt;
  }
  return wb->workbook().find_validation(sheet_index, runtime_id);
}

fm_status_t validation_not_found(const char* id) {
  return not_found("no data validation has that id", quoted_context("id", id));
}

}  // namespace

extern "C" fm_status_t fm_sheet_get_validation_at(const fm_workbook_t* wb, std::size_t sheet_index,
                                                  std::size_t validation_index, fm_data_validation_t* out) {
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
  const auto& list = wb->workbook().sheet(sheet_index).validations();
  if (auto rc = check_index(validation_index, list.size(), "validation_index"); rc != 0) {
    return rc;
  }
  fill_validation(wb, sheet_index, validation_index, out);
  return 0;
}

extern "C" fm_status_t fm_sheet_get_validation(const fm_workbook_t* wb, std::size_t sheet_index, const char* id,
                                               std::int32_t* out_present, fm_data_validation_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (id == nullptr || out_present == nullptr || out == nullptr) {
    return null_argument(id == nullptr ? "id" : (out_present == nullptr ? "out_present" : "out"));
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*out); rc != 0) {
    return rc;
  }
  if (auto rc = check_utf8({id}); rc != 0) {
    return rc;
  }
  const std::optional<std::size_t> index = locate_validation(wb, sheet_index, id);
  if (!index.has_value()) {
    reset_record(out);
    *out_present = 0;
    return 0;
  }
  fill_validation(wb, sheet_index, *index, out);
  *out_present = 1;
  return 0;
}

extern "C" fm_status_t fm_sheet_add_validation(fm_workbook_t* wb, std::size_t sheet_index,
                                               const fm_data_validation_t* v, const char** out_validation_id) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (v == nullptr || out_validation_id == nullptr) {
    return null_argument(v == nullptr ? "v" : "out_validation_id");
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*v); rc != 0) {
    return rc;
  }
  if (auto rc = validate(*v, "v"); rc != 0) {
    return rc;
  }
  const char* const formula_fields[] = {v->formula1, v->formula2};
  formulon::DataValidation out;
  std::string* const formula_slots[] = {&out.formula1, &out.formula2};
  for (std::size_t i = 0; i < 2; ++i) {
    if (formula_fields[i] != nullptr) {
      if (formula_fields[i][0] == '\0') {
        return invalid_argument(i == 0 ? "v.formula1 must not be empty" : "v.formula2 must not be empty",
                                i == 0 ? "field=v.formula1" : "field=v.formula2");
      }
      if (auto rc = check_stored_formula(wb, formula_fields[i], i == 0 ? "field=v.formula1" : "field=v.formula2",
                                         formula_slots[i]);
          rc != 0) {
        return rc;
      }
    }
  }
  out.ranges = merge_ranges_from_c(v->ranges, v->range_count);
  // `validate` bounded both enumerations to their uint8_t model domains.
  out.type = static_cast<std::uint8_t>(v->type);
  out.op = validation_operator_from_c(v->op);
  out.error_style = static_cast<std::uint8_t>(v->error_style);
  out.allow_blank = tristate_to_bool(v->allow_blank);
  out.show_input_message = tristate_to_bool(v->show_input_message);
  out.show_error_message = tristate_to_bool(v->show_error_message);
  out.show_dropdown = tristate_to_bool(v->show_in_cell_dropdown);
  out.error_title = text_or_empty(v->error_title);
  out.error_message = text_or_empty(v->error_message);
  out.prompt_title = text_or_empty(v->prompt_title);
  out.prompt_message = text_or_empty(v->prompt_message);
  for (std::size_t i = 0; i < 2; ++i) {
    if (formula_fields[i] != nullptr) {
      *formula_slots[i] = ingest_entered_formula(wb, *formula_slots[i]);
    }
  }
  ASSIGN_OR_RETURN_WITH(auto added, wb->workbook().add_validation(sheet_index, std::move(out)), set_last_error);
  *out_validation_id = publish_scratch(wb, formulon::c_api::parts::format_runtime_id(added));
  return 0;
}

namespace {

/// A patch string field: checked text and, for a formula, its stored spelling.
struct PatchedText {
  fm_patch_op_t op;
  const char* text;
  const char* field;
  bool is_formula;
  std::string stored;
};

fm_status_t check_validation_patch(const fm_workbook_t* wb, const fm_data_validation_patch_t& p,
                                   std::array<PatchedText, 6>* texts) {
  if (auto rc = formulon::c_api::parts::check_patch_ops({{p.ranges_op, "ranges", false},
                                                         {p.type_op, "type", false},
                                                         {p.op_op, "op", false},
                                                         {p.error_style_op, "error_style", false},
                                                         {p.allow_blank_op, "allow_blank", false},
                                                         {p.show_input_message_op, "show_input_message", false},
                                                         {p.show_error_message_op, "show_error_message", false},
                                                         {p.show_in_cell_dropdown_op, "show_in_cell_dropdown", false}});
      rc != 0) {
    return rc;
  }
  if (p.ranges_op == FM_PATCH_OP_SET) {
    if (auto rc = formulon::c_api::parts::check_rect_list(p.ranges, p.range_count, ""); rc != 0) {
      return rc;
    }
  }
  struct Domain {
    fm_patch_op_t op;
    std::int32_t value;
    std::int64_t max;
    const char* field;
    std::int64_t min;
  };
  const Domain domains[] = {
      {p.type_op, p.type, 7, "type", 0},
      {p.op_op, p.op, FM_COMPARISON_OPERATOR_GREATER_THAN_OR_EQUAL, "op", 0},
      {p.error_style_op, p.error_style, 2, "error_style", 0},
      {p.allow_blank_op, p.allow_blank, FM_TRISTATE_TRUE, "allow_blank", FM_TRISTATE_DEFAULT},
      {p.show_input_message_op, p.show_input_message, FM_TRISTATE_TRUE, "show_input_message", FM_TRISTATE_DEFAULT},
      {p.show_error_message_op, p.show_error_message, FM_TRISTATE_TRUE, "show_error_message", FM_TRISTATE_DEFAULT},
      {p.show_in_cell_dropdown_op, p.show_in_cell_dropdown, FM_TRISTATE_TRUE, "show_in_cell_dropdown",
       FM_TRISTATE_DEFAULT},
  };
  for (const Domain& d : domains) {
    if (d.op == FM_PATCH_OP_SET) {
      if (auto rc = formulon::c_api::parts::check_enum_domain(d.value, d.min, d.max, d.field); rc != 0) {
        return rc;
      }
    }
  }
  *texts = {{{p.formula1_op, p.formula1, "field=formula1", true, {}},
             {p.formula2_op, p.formula2, "field=formula2", true, {}},
             {p.error_title_op, p.error_title, "field=error_title", false, {}},
             {p.error_message_op, p.error_message, "field=error_message", false, {}},
             {p.prompt_title_op, p.prompt_title, "field=prompt_title", false, {}},
             {p.prompt_message_op, p.prompt_message, "field=prompt_message", false, {}}}};
  for (PatchedText& t : *texts) {
    if (auto rc = formulon::c_api::parts::check_patch_op(t.op, t.field + 6, true); rc != 0) {
      return rc;
    }
    if (t.op != FM_PATCH_OP_SET) {
      continue;
    }
    if (t.text == nullptr) {
      return formulon::c_api::parts::null_field(t.field + 6);
    }
    if (auto rc = check_utf8({t.text}); rc != 0) {
      return rc;
    }
    if (t.is_formula) {
      if (t.text[0] == '\0') {
        const std::string what = std::string(t.field + 6) + " must not be empty";
        return formulon::c_api::parts::invalid_argument(what.c_str(), t.field);
      }
      if (auto rc = check_stored_formula(wb, t.text, t.field, &t.stored); rc != 0) {
        return rc;
      }
    }
  }
  return 0;
}

}  // namespace

extern "C" fm_status_t fm_sheet_update_validation(fm_workbook_t* wb, std::size_t sheet_index, const char* id,
                                                  const fm_data_validation_patch_t* patch) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (id == nullptr || patch == nullptr) {
    return null_argument(id == nullptr ? "id" : "patch");
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*patch); rc != 0) {
    return rc;
  }
  if (auto rc = check_utf8({id}); rc != 0) {
    return rc;
  }
  const std::optional<std::size_t> index = locate_validation(wb, sheet_index, id);
  if (!index.has_value()) {
    return validation_not_found(id);
  }
  std::array<PatchedText, 6> texts{};
  if (auto rc = check_validation_patch(wb, *patch, &texts); rc != 0) {
    return rc;
  }
  formulon::DataValidation& v = wb->workbook().sheet(sheet_index).mutable_validations()[*index];
  if (patch->ranges_op == FM_PATCH_OP_SET) {
    v.ranges = merge_ranges_from_c(patch->ranges, patch->range_count);
  }
  if (patch->type_op == FM_PATCH_OP_SET) {
    v.type = static_cast<std::uint8_t>(patch->type);
  }
  if (patch->op_op == FM_PATCH_OP_SET) {
    v.op = validation_operator_from_c(patch->op);
  }
  if (patch->error_style_op == FM_PATCH_OP_SET) {
    v.error_style = static_cast<std::uint8_t>(patch->error_style);
  }
  if (patch->allow_blank_op == FM_PATCH_OP_SET) {
    v.allow_blank = tristate_to_bool(patch->allow_blank);
  }
  if (patch->show_input_message_op == FM_PATCH_OP_SET) {
    v.show_input_message = tristate_to_bool(patch->show_input_message);
  }
  if (patch->show_error_message_op == FM_PATCH_OP_SET) {
    v.show_error_message = tristate_to_bool(patch->show_error_message);
  }
  if (patch->show_in_cell_dropdown_op == FM_PATCH_OP_SET) {
    v.show_dropdown = tristate_to_bool(patch->show_in_cell_dropdown);
  }
  std::string* const slots[] = {&v.formula1,      &v.formula2,     &v.error_title,
                                &v.error_message, &v.prompt_title, &v.prompt_message};
  for (std::size_t i = 0; i < texts.size(); ++i) {
    const PatchedText& t = texts[i];
    if (t.op == FM_PATCH_OP_CLEAR) {
      slots[i]->clear();
    } else if (t.op == FM_PATCH_OP_SET) {
      *slots[i] = t.is_formula ? ingest_entered_formula(wb, t.stored) : std::string(t.text);
    }
    // A formula entered through the API is saved as one added through the object model.
    if (i < 2U && t.op != FM_PATCH_OP_KEEP) {
      v.loaded = false;
      v.read_classes.clear();
    }
  }
  return 0;
}

extern "C" fm_status_t fm_sheet_remove_validation(fm_workbook_t* wb, std::size_t sheet_index, const char* id) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (id == nullptr) {
    return null_argument("id");
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_utf8({id}); rc != 0) {
    return rc;
  }
  const std::optional<std::size_t> index = locate_validation(wb, sheet_index, id);
  if (!index.has_value()) {
    return validation_not_found(id);
  }
  std::uint32_t runtime_id = 0;
  formulon::c_api::parts::parse_runtime_id(id, &runtime_id);
  return finish_status(wb->workbook().remove_validation(sheet_index, runtime_id));
}

extern "C" fm_status_t fm_sheet_clear_validations(fm_workbook_t* wb, std::size_t sheet_index) {
  clear_last_error();
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  wb->workbook().sheet(sheet_index).mutable_validations().clear();
  return 0;
}
