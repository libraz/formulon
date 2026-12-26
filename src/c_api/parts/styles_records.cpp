//
// C ABI - the style record converters and table helpers declared in styles_records.h,
// shared by the styles mutation surface and the cell-format update.

#include "c_api/parts/styles_records.h"

#include <cmath>
#include <cstdint>
#include <string>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "io/styles_writer.h"
#include "styles.h"
#include "utils/number_text.h"

namespace formulon {
namespace c_api {
namespace parts {

/// Dedup identity for the font / fill / border tables.
///
/// `fm_styles_add_*` may only hand back an existing index when the styles
/// writer cannot tell the stored record from the candidate, so identity is
/// the XML fragment the writer emits for the record. Deriving the key from
/// the writer rather than restating its rules here folds in every
/// writer-visible field by construction — the presence flags, `<family>` /
/// `<charset>`, and the round-trip colour specifications that a
/// hand-written comparator kept missing — and keeps the linear-scan
/// comparison below and the batch hash key from drifting apart, because
/// they are the same function.
std::string font_key(const formulon::FontRecord& value) {
  return formulon::io::font_fragment(value);
}

std::string fill_key(const formulon::FillRecord& value) {
  return formulon::io::fill_fragment(value);
}

std::string border_key(const formulon::BorderRecord& value) {
  return formulon::io::border_fragment(value);
}

/// Accepts a colour specification the caller's validator has already checked with
/// `check_color_kind`; `out_argb` receives the record's legacy ARGB field.
formulon::ColorSpec color_from_c(fm_color_t src, std::uint32_t* out_argb) {
  return color_spec_from_c(src, out_argb);
}

void alignment_from_c(const fm_alignment_t& src, formulon::CellXf* out) {
  out->has_horizontal_align = src.has_horizontal != 0;
  out->horizontal_align = out->has_horizontal_align ? static_cast<std::uint8_t>(src.horizontal) : 0U;
  out->has_vertical_align = src.has_vertical != 0;
  out->vertical_align = out->has_vertical_align ? static_cast<std::uint8_t>(src.vertical) : 2U;
  out->has_wrap_text = src.has_wrap_text != 0;
  out->wrap_text = out->has_wrap_text && src.wrap_text != 0;
  out->has_shrink_to_fit = src.has_shrink_to_fit != 0;
  out->shrink_to_fit = out->has_shrink_to_fit && src.shrink_to_fit != 0;
  out->has_indent = src.has_indent != 0;
  out->indent = out->has_indent ? static_cast<std::uint32_t>(src.indent) : 0U;
  out->has_text_rotation = src.has_text_rotation != 0;
  out->text_rotation = out->has_text_rotation ? static_cast<std::uint32_t>(src.text_rotation) : 0U;
  out->has_reading_order = src.has_reading_order != 0;
  out->reading_order = out->has_reading_order ? static_cast<std::uint32_t>(src.reading_order) : 0U;
  out->has_justify_last_line = src.has_justify_last_line != 0;
  out->justify_last_line = out->has_justify_last_line && src.justify_last_line != 0;
  out->has_relative_indent = src.has_relative_indent != 0;
  out->relative_indent = out->has_relative_indent ? src.relative_indent : 0;
}

fm_alignment_t alignment_to_c(const formulon::CellXf& xf) {
  fm_alignment_t out{};
  out.has_horizontal = formulon::HasHorizontalAlign(xf) ? 1 : 0;
  out.horizontal = out.has_horizontal != 0 ? xf.horizontal_align : 0;
  out.has_vertical = formulon::HasVerticalAlign(xf) ? 1 : 0;
  out.vertical = out.has_vertical != 0 ? static_cast<std::int32_t>(xf.vertical_align)
                                       : static_cast<std::int32_t>(FM_VERTICAL_ALIGN_BOTTOM);
  out.has_wrap_text = formulon::HasWrapText(xf) ? 1 : 0;
  out.wrap_text = xf.wrap_text ? 1 : 0;
  out.has_shrink_to_fit = xf.has_shrink_to_fit ? 1 : 0;
  out.shrink_to_fit = (xf.has_shrink_to_fit && xf.shrink_to_fit) ? 1 : 0;
  out.has_indent = xf.has_indent ? 1 : 0;
  out.indent = xf.has_indent ? static_cast<std::int32_t>(xf.indent) : 0;
  out.has_text_rotation = xf.has_text_rotation ? 1 : 0;
  out.text_rotation = xf.has_text_rotation ? static_cast<std::int32_t>(xf.text_rotation) : 0;
  out.has_reading_order = xf.has_reading_order ? 1 : 0;
  out.reading_order = xf.has_reading_order ? static_cast<int32_t>(xf.reading_order) : 0;
  out.has_justify_last_line = formulon::HasJustifyLastLine(xf) ? 1 : 0;
  out.justify_last_line = xf.justify_last_line ? 1 : 0;
  out.has_relative_indent = xf.has_relative_indent ? 1 : 0;
  out.relative_indent = xf.has_relative_indent ? xf.relative_indent : 0;
  return out;
}

void protection_from_c(const fm_cell_protection_t& src, formulon::CellXf* out) {
  out->has_locked = src.has_locked != 0;
  out->locked = !out->has_locked || src.locked != 0;
  out->has_hidden = src.has_hidden != 0;
  out->hidden = out->has_hidden && src.hidden != 0;
}

fm_cell_protection_t protection_to_c(const formulon::CellXf& xf) {
  fm_cell_protection_t out{};
  out.has_locked = formulon::HasLocked(xf) ? 1 : 0;
  out.locked = (!out.has_locked || xf.locked) ? 1 : 0;
  out.has_hidden = formulon::HasHidden(xf) ? 1 : 0;
  out.hidden = (out.has_hidden != 0 && xf.hidden) ? 1 : 0;
  return out;
}

/// A stated font size is `1..409` points, Excel's font-size box range.
fm_status_t check_font_size_pt(double size_pt) {
  if (size_pt < 1.0 || size_pt > 409.0) {
    return invalid_argument("size_pt must be in 1..409", "size_pt=" + fixed_string(size_pt, 6));
  }
  return 0;
}

double finite_or_zero(double value) noexcept {
  return std::isfinite(value) ? value : 0.0;
}

formulon::FillRecord fill_from_c(const fm_fill_t& record) {
  formulon::FillRecord out;
  out.pattern = static_cast<std::uint8_t>(record.pattern);
  out.fg = color_from_c(record.foreground, &out.fg_argb);
  out.bg = color_from_c(record.background, &out.bg_argb);
  if (record.has_gradient != 0) {
    out.has_gradient = true;
    // The pattern fields do not exist on a gradient fill; clearing them keeps
    // records that differ only there from comparing unequal.
    out.pattern = 0;
    out.fg_argb = 0;
    out.bg_argb = 0;
    out.fg = formulon::ColorSpec{};
    out.bg = formulon::ColorSpec{};
    formulon::GradientFill& gradient = out.gradient;
    gradient.path = record.gradient_type == FM_GRADIENT_TYPE_PATH;
    gradient.degree = finite_or_zero(record.gradient_angle_deg);
    gradient.left = finite_or_zero(record.gradient_left);
    gradient.right = finite_or_zero(record.gradient_right);
    gradient.top = finite_or_zero(record.gradient_top);
    gradient.bottom = finite_or_zero(record.gradient_bottom);
    // `validate` has already refused a count past `kMaxGradientStops`.
    const std::size_t count = record.gradient_stops == nullptr ? 0U : record.gradient_stop_count;
    gradient.stops.reserve(count);
    for (std::size_t i = 0; i < count; ++i) {
      const fm_gradient_stop_t& in = record.gradient_stops[i];
      formulon::GradientStop stop;
      stop.position = finite_or_zero(in.position);
      stop.color = color_from_c(in.color, &stop.argb);
      gradient.stops.push_back(stop);
    }
  }
  return out;
}

void ensure_default_style_roots(formulon::StylesTable& styles) {
  if (styles.fonts.empty()) {
    styles.fonts.push_back(formulon::FontRecord{});
  }
  if (styles.fills.empty()) {
    styles.fills.push_back(formulon::FillRecord{});
  }
  if (styles.borders.empty()) {
    styles.borders.emplace_back();
  }
}

void ensure_default_cell_xf(formulon::StylesTable& styles) {
  ensure_default_style_roots(styles);
  if (styles.cell_xfs.empty()) {
    styles.cell_xfs.push_back(formulon::CellXf{});
  }
}

}  // namespace parts
}  // namespace c_api
}  // namespace formulon
