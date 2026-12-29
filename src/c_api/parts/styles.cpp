//
// C ABI - styles surface (cell xf bindings, fonts, fills, borders, num
// formats, cell styles). The mutation side lives in styles_mutate.cpp.

#include "styles.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <limits>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "c_api/parts/struct_v1_sizes.h"
#include "c_api/parts/styles_records.h"
#include "cell.h"
#include "io/styles_reader.h"
#include "sheet.h"
#include "sheet_name.h"
#include "utils/error.h"
#include "utils/index_sort.h"
#include "workbook.h"

using formulon::c_api::parts::alignment_to_c;
using formulon::c_api::parts::check_cell_xf_index;
using formulon::c_api::parts::check_index;
using formulon::c_api::parts::check_record_size;
using formulon::c_api::parts::check_sheet;
using formulon::c_api::parts::check_sheet_area;
using formulon::c_api::parts::check_sheet_cell;
using formulon::c_api::parts::check_utf8;
using formulon::c_api::parts::check_wb_pointers;
using formulon::c_api::parts::clear_last_error;
using formulon::c_api::parts::finish_status;
using formulon::c_api::parts::fresh_arena;
using formulon::c_api::parts::null_argument;
using formulon::c_api::parts::protection_to_c;
using formulon::c_api::parts::reset_record;
using formulon::c_api::parts::resolve_num_fmt_code;
using formulon::c_api::parts::saturate_int32;
using formulon::c_api::parts::SheetUse;
using formulon::c_api::parts::tristate_of;

extern "C" fm_status_t fm_sheet_get_cell_xf_index(const fm_workbook_t* wb, size_t sheet_index, uint32_t row,
                                                  uint32_t col, int32_t* out_present, uint32_t* out_xf_index) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_present, out_xf_index}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet_cell(wb, sheet_index, SheetUse::kWorksheet, row, col); rc != 0) {
    return rc;
  }
  const std::optional<formulon::StyleSlot> slot = wb->workbook().sheet(sheet_index).cell_style_at(row, col);
  *out_present = slot.has_value() ? 1 : 0;
  *out_xf_index = slot.has_value() ? slot->xf : 0U;
  return 0;
}

extern "C" fm_status_t fm_sheet_set_cell_xf_index(fm_workbook_t* wb, size_t sheet_index, uint32_t row, uint32_t col,
                                                  uint32_t xf_index) {
  clear_last_error();
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_cell_xf_index(wb, xf_index); rc != 0) {
    return rc;
  }
  return finish_status(wb->workbook().set_cell_xf_index(sheet_index, row, col, xf_index));
}

extern "C" fm_status_t fm_sheet_reset_cell_xf_index(fm_workbook_t* wb, size_t sheet_index, uint32_t row, uint32_t col) {
  clear_last_error();
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  return finish_status(wb->workbook().clear_cell_xf_index(sheet_index, row, col));
}

extern "C" fm_status_t fm_sheet_set_range_xf_index(fm_workbook_t* wb, size_t sheet_index, const fm_cell_rect_t* range,
                                                   uint32_t xf_index) {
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
  if (auto rc = check_cell_xf_index(wb, xf_index); rc != 0) {
    return rc;
  }
  const formulon::StyleRect rect{range->first_row, range->first_col, range->last_row, range->last_col};
  return finish_status(wb->workbook().set_range_xf_index(sheet_index, rect, xf_index));
}

namespace {

/// Projects one engine record onto the flat C record. The whole model is
/// carried, so both XF tables share this and neither getter is lossy.
void cell_xf_to_c(const formulon::CellXf& xf, fm_cell_xf_t* out) {
  out->font_index = xf.font_index;
  out->fill_index = xf.fill_index;
  out->border_index = xf.border_index;
  out->num_fmt_id = xf.num_fmt_id;
  out->style_xf_index = xf.xf_id;
  out->has_alignment = formulon::HasAlignment(xf) ? 1 : 0;
  out->alignment = alignment_to_c(xf);
  out->apply_number_format = tristate_of(xf.apply_number_format);
  out->apply_font = tristate_of(xf.apply_font);
  out->apply_fill = tristate_of(xf.apply_fill);
  out->apply_border = tristate_of(xf.apply_border);
  out->apply_alignment = tristate_of(xf.apply_alignment);
  out->apply_protection = tristate_of(xf.apply_protection);
  out->quote_prefix = xf.quote_prefix ? 1 : 0;
  out->has_protection = xf.has_protection ? 1 : 0;
  out->protection = protection_to_c(xf);
}

}  // namespace

extern "C" fm_status_t fm_workbook_get_cell_xf_at(const fm_workbook_t* wb, uint32_t xf_index, fm_cell_xf_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out}); rc != 0) {
    return rc;
  }
  if (auto rc = check_cell_xf_index(wb, xf_index); rc != 0) {
    return rc;
  }
  cell_xf_to_c(wb->workbook().styles().cell_xfs[xf_index], out);
  return 0;
}

namespace {

/// Projects a model font onto the public record. Every field the styles
/// writer can observe is carried, including the presence flags and the
/// round-trip colour specification, so `fm_workbook_add_font(out)` names the
/// record it was read from instead of appending a lossy copy of it.
void font_to_c(const formulon::FontRecord& f, fm_font_t* out) noexcept {
  out->name = f.name.empty() ? nullptr : f.name.c_str();
  out->size_pt = f.size;
  out->bold = f.bold ? 1 : 0;
  out->italic = f.italic ? 1 : 0;
  out->strike = f.strike ? 1 : 0;
  out->has_bold = f.has_bold ? 1 : 0;
  out->has_italic = f.has_italic ? 1 : 0;
  out->has_strike = f.has_strike ? 1 : 0;
  out->has_family = f.has_family ? 1 : 0;
  out->has_charset = f.has_charset ? 1 : 0;
  out->has_size_pt = f.has_size ? 1 : 0;
  out->outline = f.outline ? 1 : 0;
  out->shadow = f.shadow ? 1 : 0;
  out->condense = f.condense ? 1 : 0;
  out->extend = f.extend ? 1 : 0;
  out->has_outline = f.has_outline ? 1 : 0;
  out->has_shadow = f.has_shadow ? 1 : 0;
  out->has_condense = f.has_condense ? 1 : 0;
  out->has_extend = f.has_extend ? 1 : 0;
  out->underline = f.underline;
  out->vert_align = f.vert_align;
  out->family = f.family;
  out->charset = f.charset;
  out->scheme = f.scheme;
  out->color = formulon::c_api::parts::color_spec_to_c(f.color, f.color_argb);
}

void fill_to_c(const formulon::FillRecord& f, fm_fill_t* out,
               formulon::c_api::BorrowedArrayArena<fm_gradient_stop_t>& stop_arena) {
  out->pattern = f.pattern;
  out->foreground = formulon::c_api::parts::color_spec_to_c(f.fg, f.fg_argb);
  out->background = formulon::c_api::parts::color_spec_to_c(f.bg, f.bg_argb);
  out->has_gradient = f.has_gradient ? 1 : 0;
  out->gradient_type = f.gradient.path ? FM_GRADIENT_TYPE_PATH : FM_GRADIENT_TYPE_LINEAR;
  out->gradient_angle_deg = f.gradient.degree;
  out->gradient_left = f.gradient.left;
  out->gradient_right = f.gradient.right;
  out->gradient_top = f.gradient.top;
  out->gradient_bottom = f.gradient.bottom;
  out->gradient_stops = nullptr;
  out->gradient_stop_count = 0;
  if (!f.has_gradient) {
    return;
  }
  std::vector<fm_gradient_stop_t> stops;
  stops.reserve(f.gradient.stops.size());
  for (const formulon::GradientStop& stop : f.gradient.stops) {
    fm_gradient_stop_t c{};
    c.position = stop.position;
    c.color = formulon::c_api::parts::color_spec_to_c(stop.color, stop.argb);
    stops.push_back(c);
  }
  out->gradient_stop_count = static_cast<std::uint32_t>(stops.size());
  out->gradient_stops = stop_arena.adopt(std::move(stops));
}

void border_side_to_c(const formulon::BorderSide& src, fm_border_side_t* out) noexcept {
  out->style = src.style;
  out->color = formulon::c_api::parts::color_spec_to_c(src.color, src.color_argb);
}

void border_to_c(const formulon::BorderRecord& b, fm_border_t* out) noexcept {
  border_side_to_c(b.left, &out->left);
  border_side_to_c(b.right, &out->right);
  border_side_to_c(b.top, &out->top);
  border_side_to_c(b.bottom, &out->bottom);
  border_side_to_c(b.diagonal, &out->diagonal);
  out->diagonal_up = b.diagonal_up ? 1 : 0;
  out->diagonal_down = b.diagonal_down ? 1 : 0;
}

}  // namespace

extern "C" fm_status_t fm_workbook_get_font_at(const fm_workbook_t* wb, uint32_t font_index, fm_font_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out}); rc != 0) {
    return rc;
  }
  const formulon::StylesTable& styles = wb->workbook().styles();
  if (auto rc = check_index(font_index, styles.fonts.size(), "font_index"); rc != 0) {
    return rc;
  }
  font_to_c(styles.fonts[font_index], out);
  return 0;
}

extern "C" fm_status_t fm_workbook_get_number_format(const fm_workbook_t* wb, uint32_t num_fmt_id, int32_t* out_present,
                                                     const char** out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_present, out}); rc != 0) {
    return rc;
  }
  *out_present = 0;
  *out = nullptr;
  // Stored ids are 16-bit, so a wider one names no format.
  std::optional<std::string_view> resolved;
  if (num_fmt_id <= std::numeric_limits<std::uint16_t>::max()) {
    resolved = resolve_num_fmt_code(wb->workbook(), static_cast<std::uint16_t>(num_fmt_id));
  }
  if (resolved.has_value()) {
    *out = resolved->data();
    *out_present = 1;
  }
  return 0;
}

namespace {

// The ids of the workbook's declared `<numFmts>` entries, ascending and
// each listed once.
std::vector<std::uint32_t> declared_num_fmt_ids(const formulon::StylesTable& styles) {
  std::vector<std::uint32_t> ids;
  ids.reserve(styles.num_fmts.size());
  for (const formulon::NumFmtRecord& record : styles.num_fmts) {
    ids.push_back(record.id);
  }
  formulon::sort_ascending(ids);
  ids.erase(std::unique(ids.begin(), ids.end()), ids.end());
  return ids;
}

}  // namespace

extern "C" fm_status_t fm_workbook_get_number_format_count(const fm_workbook_t* wb, size_t* out_count) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_count}); rc != 0) {
    return rc;
  }
  *out_count = declared_num_fmt_ids(wb->workbook().styles()).size();
  return 0;
}

extern "C" fm_status_t fm_workbook_get_number_format_at(const fm_workbook_t* wb, size_t index,
                                                        fm_number_format_info_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out}); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*out); rc != 0) {
    return rc;
  }
  const std::vector<std::uint32_t> ids = declared_num_fmt_ids(wb->workbook().styles());
  if (auto rc = check_index(index, ids.size(), "index"); rc != 0) {
    return rc;
  }
  const std::optional<std::string_view> resolved =
      resolve_num_fmt_code(wb->workbook(), static_cast<std::uint16_t>(ids[index]));
  reset_record(out);
  out->num_fmt_id = ids[index];
  out->number_format = resolved.has_value() ? resolved->data() : "";
  return 0;
}

extern "C" fm_status_t fm_workbook_get_fill_at(const fm_workbook_t* wb, uint32_t fill_index, fm_fill_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out}); rc != 0) {
    return rc;
  }
  const formulon::StylesTable& styles = wb->workbook().styles();
  if (auto rc = check_index(fill_index, styles.fills.size(), "fill_index"); rc != 0) {
    return rc;
  }
  fill_to_c(styles.fills[fill_index], out, fresh_arena(wb, &fm_workbook_t::gradient_stop_scratch));
  return 0;
}

extern "C" fm_status_t fm_workbook_get_border_at(const fm_workbook_t* wb, uint32_t border_index, fm_border_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out}); rc != 0) {
    return rc;
  }
  const formulon::StylesTable& styles = wb->workbook().styles();
  if (auto rc = check_index(border_index, styles.borders.size(), "border_index"); rc != 0) {
    return rc;
  }
  border_to_c(styles.borders[border_index], out);
  return 0;
}

extern "C" fm_status_t fm_workbook_get_dxf_count(const fm_workbook_t* wb, size_t* out_count) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_count}); rc != 0) {
    return rc;
  }
  *out_count = wb->workbook().styles().dxfs.size();
  return 0;
}

extern "C" fm_status_t fm_workbook_get_dxf_at(const fm_workbook_t* wb, uint32_t dxf_index, fm_dxf_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out}); rc != 0) {
    return rc;
  }
  const formulon::StylesTable& styles = wb->workbook().styles();
  if (auto rc = check_index(dxf_index, styles.dxfs.size(), "dxf_index"); rc != 0) {
    return rc;
  }
  *out = fm_dxf_t{};
  formulon::c_api::BorrowedArrayArena<fm_gradient_stop_t>& stops =
      fresh_arena(wb, &fm_workbook_t::gradient_stop_scratch);
  const formulon::DifferentialFormat& dxf = styles.dxfs[dxf_index];
  out->has_font = dxf.has_font ? 1 : 0;
  if (dxf.has_font) {
    font_to_c(dxf.font, &out->font);
  }
  out->has_fill = dxf.has_fill ? 1 : 0;
  if (dxf.has_fill) {
    fill_to_c(dxf.fill, &out->fill, stops);
  }
  out->has_border = dxf.has_border ? 1 : 0;
  if (dxf.has_border) {
    border_to_c(dxf.border, &out->border);
  }
  if (dxf.has_num_fmt) {
    // A code read from a file reads as stored; one the API set reads back as its id does.
    if (dxf.num_fmt_loaded && !dxf.num_fmt_code.empty()) {
      out->number_format = dxf.num_fmt_code.c_str();
    } else if (auto resolved = resolve_num_fmt_code(wb->workbook(), dxf.num_fmt_id);
               resolved.has_value() && !resolved->empty()) {
      out->number_format = resolved->data();
    } else if (!dxf.num_fmt_code.empty()) {
      out->number_format = dxf.num_fmt_code.c_str();
    }
  }
  out->has_alignment = dxf.alignment_xml.empty() ? 0 : 1;
  // An absent element reads as the schema defaults, as on a cell xf; a stored attribute outside the modelled
  // ranges reads as omitted.
  formulon::CellXf alignment;
  if (out->has_alignment != 0) {
    formulon::io::read_alignment_xml(dxf.alignment_xml, &alignment);
  }
  out->alignment = alignment_to_c(alignment);
  out->has_protection = dxf.protection_xml.empty() ? 0 : 1;
  // An absent element reads as the schema defaults; a stored attribute that is not a boolean reads as omitted.
  formulon::CellXf protection;
  if (out->has_protection != 0) {
    formulon::io::read_protection_xml(dxf.protection_xml, &protection);
  }
  out->protection = protection_to_c(protection);
  return 0;
}

// `fm_styles_get_{font,fill,border,cell_xf}_count` are now emitted by
// the binding codegen (see `src/c_api/generated/styles_counts.cpp`).
// `fm_workbook_get_cell_style_count` /
// `fm_workbook_get_cell_style_xf_count` stay hand-written because the JS
// surface only exposes them on the embind binding; they are not part of
// the cross-binding manifest.

extern "C" fm_status_t fm_workbook_get_cell_style_count(const fm_workbook_t* wb, size_t* out_count) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_count}); rc != 0) {
    return rc;
  }
  *out_count = wb->workbook().styles().cell_styles.size();
  return 0;
}

extern "C" fm_status_t fm_workbook_get_cell_style_at(const fm_workbook_t* wb, size_t index, fm_cell_style_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out}); rc != 0) {
    return rc;
  }
  const formulon::StylesTable& styles = wb->workbook().styles();
  if (auto rc = check_index(index, styles.cell_styles.size(), "index"); rc != 0) {
    return rc;
  }
  const formulon::CellStyleRecord& cs = styles.cell_styles[index];
  out->name = cs.name.c_str();
  out->style_xf_index = cs.xf_id;
  const bool builtin = cs.builtin_id != formulon::CellStyleRecord::kBuiltinIdNone;
  out->has_builtin_id = builtin ? 1 : 0;
  out->builtin_id = builtin ? saturate_int32(cs.builtin_id) : 0;
  out->outline_level = saturate_int32(cs.i_level);
  out->hidden = cs.hidden ? 1 : 0;
  out->custom_builtin = cs.custom_builtin ? 1 : 0;
  return 0;
}

extern "C" fm_status_t fm_workbook_get_cell_style(const fm_workbook_t* wb, const char* name, int32_t* out_present,
                                                  fm_cell_style_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {name, out_present, out}); rc != 0) {
    return rc;
  }
  if (auto rc = check_utf8({name}); rc != 0) {
    return rc;
  }
  *out_present = 0;
  *out = fm_cell_style_t{};
  const std::size_t found = formulon::resolve_cell_style(wb->workbook().styles(), name, wb->workbook().excel_profile());
  if (found == formulon::sheet_names::kNotFound) {
    return 0;
  }
  *out_present = 1;
  return fm_workbook_get_cell_style_at(wb, found, out);
}

extern "C" fm_status_t fm_workbook_get_cell_style_xf_count(const fm_workbook_t* wb, size_t* out_count) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_count}); rc != 0) {
    return rc;
  }
  *out_count = wb->workbook().styles().cell_style_xfs.size();
  return 0;
}

extern "C" fm_status_t fm_workbook_get_cell_style_xf_at(const fm_workbook_t* wb, uint32_t cell_style_xf_index,
                                                        fm_cell_xf_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out}); rc != 0) {
    return rc;
  }
  const formulon::StylesTable& styles = wb->workbook().styles();
  if (auto rc = check_index(cell_style_xf_index, styles.cell_style_xfs.size(), "cell_style_xf_index"); rc != 0) {
    return rc;
  }
  cell_xf_to_c(styles.cell_style_xfs[cell_style_xf_index], out);
  // A named-style xf is itself the parent, so it never carries an `xfId`.
  out->style_xf_index = 0;
  return 0;
}
