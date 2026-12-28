//
// C ABI - cell-format patch: `fm_sheet_update_cell_format` merges a font / fill / border / alignment / protection /
// number-format patch into every XF a selection resolves to and remaps the selection onto the results.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <initializer_list>
#include <string>
#include <utility>
#include <vector>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "c_api/parts/struct_v1_sizes.h"
#include "c_api/parts/styles_records.h"
#include "font_completion.h"
#include "io/theme_part.h"
#include "style_region.h"
#include "styles.h"
#include "utils/status_macros.h"
#include "workbook.h"

using formulon::c_api::parts::add_num_fmt_code;
using formulon::c_api::parts::border_key;
using formulon::c_api::parts::check_color;
using formulon::c_api::parts::check_enum_domain;
using formulon::c_api::parts::check_finite;
using formulon::c_api::parts::check_flag;
using formulon::c_api::parts::check_font_size_pt;
using formulon::c_api::parts::check_patch_op;
using formulon::c_api::parts::check_patch_ops;
using formulon::c_api::parts::check_record_size;
using formulon::c_api::parts::check_sheet;
using formulon::c_api::parts::check_sheet_rect;
using formulon::c_api::parts::check_utf8;
using formulon::c_api::parts::check_wb_pointers;
using formulon::c_api::parts::clear_last_error;
using formulon::c_api::parts::color_from_c;
using formulon::c_api::parts::empty_field;
using formulon::c_api::parts::ensure_default_cell_xf;
using formulon::c_api::parts::fill_from_c;
using formulon::c_api::parts::fill_key;
using formulon::c_api::parts::find_or_append_record;
using formulon::c_api::parts::finish_status;
using formulon::c_api::parts::font_key;
using formulon::c_api::parts::HeldFills;
using formulon::c_api::parts::invalid_argument;
using formulon::c_api::parts::is_held_setting;
using formulon::c_api::parts::kLastReadingOrder;
using formulon::c_api::parts::kMaxFontCharset;
using formulon::c_api::parts::kMaxIndent;
using formulon::c_api::parts::kMaxTextRotation;
using formulon::c_api::parts::kVerticalTextRotation;
using formulon::c_api::parts::member_path;
using formulon::c_api::parts::null_field;
using formulon::c_api::parts::patch_op_is_set;
using formulon::c_api::parts::set_last_error;
using formulon::c_api::parts::SheetUse;
using formulon::c_api::parts::validate;

namespace {

bool states(fm_patch_op_t op) noexcept {
  return op != FM_PATCH_OP_KEEP;
}

bool states_any(const fm_font_patch_t& p) noexcept {
  return states(p.name_op) || states(p.size_pt_op) || states(p.bold_op) || states(p.italic_op) || states(p.strike_op) ||
         states(p.outline_op) || states(p.shadow_op) || states(p.condense_op) || states(p.extend_op) ||
         states(p.underline_op) || states(p.vert_align_op) || states(p.family_op) || states(p.charset_op) ||
         states(p.scheme_op) || states(p.color_op);
}

bool states_any(const fm_fill_patch_t& p) noexcept {
  return states(p.pattern_op) || states(p.foreground_op) || states(p.background_op) || states(p.gradient_op);
}

bool states_any(const fm_border_side_patch_t& p) noexcept {
  return states(p.style_op) || states(p.color_op);
}

bool states_any(const fm_border_patch_t& p) noexcept {
  return states_any(p.left) || states_any(p.right) || states_any(p.top) || states_any(p.bottom) ||
         states_any(p.diagonal) || states(p.diagonal_up_op) || states(p.diagonal_down_op);
}

bool states_any(const fm_alignment_patch_t& p) noexcept {
  return states(p.horizontal_op) || states(p.vertical_op) || states(p.wrap_text_op) || states(p.shrink_to_fit_op) ||
         states(p.indent_op) || states(p.text_rotation_op) || states(p.reading_order_op) ||
         states(p.justify_last_line_op) || states(p.relative_indent_op);
}

bool sets_any(const fm_alignment_patch_t& p) noexcept {
  return patch_op_is_set(p.horizontal_op) || patch_op_is_set(p.vertical_op) || patch_op_is_set(p.wrap_text_op) ||
         patch_op_is_set(p.shrink_to_fit_op) || patch_op_is_set(p.indent_op) || patch_op_is_set(p.text_rotation_op) ||
         patch_op_is_set(p.reading_order_op) || patch_op_is_set(p.justify_last_line_op) ||
         patch_op_is_set(p.relative_indent_op);
}

bool states_any(const fm_cell_protection_patch_t& p) noexcept {
  return states(p.locked_op) || states(p.hidden_op);
}

bool sets_any(const fm_cell_protection_patch_t& p) noexcept {
  return patch_op_is_set(p.locked_op) || patch_op_is_set(p.hidden_op);
}

// ---- validation -------------------------------------------------------------------------------------------------

// `value` is an ordinal of `0..max` when `op` sets it.
fm_status_t check_set_enum(fm_patch_op_t op, std::int64_t value, std::int64_t max, const char* field) {
  return patch_op_is_set(op) ? check_enum_domain(value, 0, max, field) : 0;
}

fm_status_t check_set_color(fm_patch_op_t op, const fm_color_t& color, const std::string& path) {
  return patch_op_is_set(op) ? check_color(color, path) : 0;
}

struct PatchFlag {
  fm_patch_op_t op;
  std::int32_t value;
  const char* field;
};

// Each flag its op sets is `0` or `1`.
fm_status_t check_set_flags(std::initializer_list<PatchFlag> flags) {
  for (const PatchFlag& flag : flags) {
    if (patch_op_is_set(flag.op)) {
      if (auto rc = check_flag(flag.value, flag.field); rc != 0) {
        return rc;
      }
    }
  }
  return 0;
}

fm_status_t validate_font(const fm_font_patch_t& p) {
  if (auto rc = check_patch_ops({{p.name_op, "font.name", true},
                                 {p.size_pt_op, "font.size_pt", true},
                                 {p.bold_op, "font.bold", true},
                                 {p.italic_op, "font.italic", true},
                                 {p.strike_op, "font.strike", true},
                                 {p.outline_op, "font.outline", true},
                                 {p.shadow_op, "font.shadow", true},
                                 {p.condense_op, "font.condense", true},
                                 {p.extend_op, "font.extend", true},
                                 {p.family_op, "font.family", true},
                                 {p.charset_op, "font.charset", true},
                                 {p.color_op, "font.color", true}});
      rc != 0) {
    return rc;
  }
  if (auto rc = check_patch_ops({{p.underline_op, "font.underline", false},
                                 {p.vert_align_op, "font.vert_align", false},
                                 {p.scheme_op, "font.scheme", false}});
      rc != 0) {
    return rc;
  }
  if (auto rc = check_set_flags({{p.bold_op, p.bold, "font.bold"},
                                 {p.italic_op, p.italic, "font.italic"},
                                 {p.strike_op, p.strike, "font.strike"},
                                 {p.outline_op, p.outline, "font.outline"},
                                 {p.shadow_op, p.shadow, "font.shadow"},
                                 {p.condense_op, p.condense, "font.condense"},
                                 {p.extend_op, p.extend, "font.extend"}});
      rc != 0) {
    return rc;
  }
  if (patch_op_is_set(p.name_op)) {
    if (p.name == nullptr) {
      return null_field("font.name");
    }
    if (p.name[0] == '\0') {
      return empty_field("font.name");
    }
    if (auto rc = check_utf8(p.name, "field", "font.name"); rc != 0) {
      return rc;
    }
  }
  if (patch_op_is_set(p.size_pt_op)) {
    if (auto rc = check_finite(p.size_pt, "font.size_pt"); rc != 0) {
      return rc;
    }
    if (auto rc = check_font_size_pt(p.size_pt, "font"); rc != 0) {
      return rc;
    }
  }
  if (auto rc = check_set_enum(p.underline_op, p.underline, FM_UNDERLINE_STYLE_DOUBLE_ACCOUNTING, "font.underline");
      rc != 0) {
    return rc;
  }
  if (auto rc = check_set_enum(p.vert_align_op, p.vert_align, FM_FONT_VERTICAL_ALIGN_SUBSCRIPT, "font.vert_align");
      rc != 0) {
    return rc;
  }
  if (auto rc = check_set_enum(p.family_op, p.family, FM_FONT_FAMILY_DECORATIVE, "font.family"); rc != 0) {
    return rc;
  }
  if (auto rc = check_set_enum(p.charset_op, p.charset, kMaxFontCharset, "font.charset"); rc != 0) {
    return rc;
  }
  if (auto rc = check_set_enum(p.scheme_op, p.scheme, FM_FONT_SCHEME_MINOR, "font.scheme"); rc != 0) {
    return rc;
  }
  return check_set_color(p.color_op, p.color, "font.color");
}

// The `fm_fill_t` a gradient `SET` states: the caller's gradient fields, read as a gradient fill.
fm_fill_t gradient_fill_of(const fm_fill_patch_t& p) {
  fm_fill_t fill = *p.gradient;
  fill.has_gradient = 1;
  fill.pattern = FM_FILL_PATTERN_NONE;
  return fill;
}

fm_status_t validate_fill(const fm_fill_patch_t& p) {
  if (auto rc = check_patch_ops({{p.pattern_op, "fill.pattern", false},
                                 {p.foreground_op, "fill.foreground", false},
                                 {p.background_op, "fill.background", false}});
      rc != 0) {
    return rc;
  }
  if (auto rc = check_patch_op(p.gradient_op, "fill.gradient", true); rc != 0) {
    return rc;
  }
  if (auto rc = check_set_enum(p.pattern_op, p.pattern, FM_FILL_PATTERN_GRAY0625, "fill.pattern"); rc != 0) {
    return rc;
  }
  if (auto rc = check_set_color(p.foreground_op, p.foreground, "fill.foreground"); rc != 0) {
    return rc;
  }
  if (auto rc = check_set_color(p.background_op, p.background, "fill.background"); rc != 0) {
    return rc;
  }
  // The gradient itself is checked by `check_gradient`, which needs the range's fills.
  if (patch_op_is_set(p.gradient_op) && p.gradient == nullptr) {
    return null_field("fill.gradient");
  }
  return 0;
}

fm_status_t validate_side(const fm_border_side_patch_t& p, const std::string& path) {
  const std::string style = member_path(path, "style");
  const std::string color_kind = member_path(path, "color.kind");
  if (auto rc = check_patch_ops({{p.style_op, style.c_str(), false}, {p.color_op, color_kind.c_str(), false}});
      rc != 0) {
    return rc;
  }
  if (auto rc = check_set_enum(p.style_op, p.style, FM_BORDER_STYLE_SLANT_DASH_DOT, style.c_str()); rc != 0) {
    return rc;
  }
  return check_set_color(p.color_op, p.color, member_path(path, "color"));
}

fm_status_t validate_border(const fm_border_patch_t& p) {
  if (auto rc = check_patch_ops(
          {{p.diagonal_up_op, "border.diagonal_up", false}, {p.diagonal_down_op, "border.diagonal_down", false}});
      rc != 0) {
    return rc;
  }
  if (auto rc = check_set_flags({{p.diagonal_up_op, p.diagonal_up, "border.diagonal_up"},
                                 {p.diagonal_down_op, p.diagonal_down, "border.diagonal_down"}});
      rc != 0) {
    return rc;
  }
  if (auto rc = validate_side(p.left, "border.left"); rc != 0) {
    return rc;
  }
  if (auto rc = validate_side(p.right, "border.right"); rc != 0) {
    return rc;
  }
  if (auto rc = validate_side(p.top, "border.top"); rc != 0) {
    return rc;
  }
  if (auto rc = validate_side(p.bottom, "border.bottom"); rc != 0) {
    return rc;
  }
  return validate_side(p.diagonal, "border.diagonal");
}

fm_status_t validate_alignment(const fm_alignment_patch_t& p) {
  if (auto rc = check_patch_ops({{p.horizontal_op, "alignment.horizontal", true},
                                 {p.vertical_op, "alignment.vertical", true},
                                 {p.wrap_text_op, "alignment.wrap_text", true},
                                 {p.shrink_to_fit_op, "alignment.shrink_to_fit", true},
                                 {p.indent_op, "alignment.indent", true},
                                 {p.text_rotation_op, "alignment.text_rotation", true},
                                 {p.reading_order_op, "alignment.reading_order", true},
                                 {p.justify_last_line_op, "alignment.justify_last_line", true},
                                 {p.relative_indent_op, "alignment.relative_indent", true}});
      rc != 0) {
    return rc;
  }
  if (auto rc = check_set_flags({{p.wrap_text_op, p.wrap_text, "alignment.wrap_text"},
                                 {p.shrink_to_fit_op, p.shrink_to_fit, "alignment.shrink_to_fit"},
                                 {p.justify_last_line_op, p.justify_last_line, "alignment.justify_last_line"}});
      rc != 0) {
    return rc;
  }
  if (auto rc = check_set_enum(p.horizontal_op, p.horizontal, FM_HORIZONTAL_ALIGN_DISTRIBUTED, "alignment.horizontal");
      rc != 0) {
    return rc;
  }
  if (auto rc = check_set_enum(p.vertical_op, p.vertical, FM_VERTICAL_ALIGN_DISTRIBUTED, "alignment.vertical");
      rc != 0) {
    return rc;
  }
  if (auto rc = check_set_enum(p.reading_order_op, p.reading_order, kLastReadingOrder, "alignment.reading_order");
      rc != 0) {
    return rc;
  }
  return check_set_enum(p.indent_op, p.indent, kMaxIndent, "alignment.indent");
}

fm_status_t validate_protection(const fm_cell_protection_patch_t& p) {
  if (auto rc = check_patch_ops({{p.locked_op, "protection.locked", true}, {p.hidden_op, "protection.hidden", true}});
      rc != 0) {
    return rc;
  }
  return check_set_flags({{p.locked_op, p.locked, "protection.locked"}, {p.hidden_op, p.hidden, "protection.hidden"}});
}

// ---- merging ----------------------------------------------------------------------------------------------------

// An optional on/off style flag: SET writes it (explicit off included), CLEAR returns it to absent.
void apply_toggle(fm_patch_op_t op, int32_t value, bool* has, bool* flag) noexcept {
  if (patch_op_is_set(op)) {
    *has = true;
    *flag = value != 0;
  } else if (op == FM_PATCH_OP_CLEAR) {
    *has = false;
    *flag = false;
  }
}

// The family and charset a font renamed to a new face takes when the patch states neither: the Normal font's own when
// the face is the Normal face, else the measured row of the face under `locale`, else neither.
void complete_renamed_font(formulon::FontRecord* font, const formulon::FontRecord& normal,
                           formulon::ExcelLocale locale) {
  if (font->name == normal.name) {
    font->has_family = normal.has_family;
    font->family = normal.family;
    font->has_charset = normal.has_charset;
    font->charset = normal.charset;
    return;
  }
  const formulon::FontCompletion* row = formulon::find_font_completion(font->name);
  font->family = row != nullptr ? formulon::completion_family(*row, locale) : 0U;
  font->has_family = font->family != 0U;
  font->charset = row != nullptr ? row->charset : 0U;
  font->has_charset = font->charset != 0U;
}

formulon::FontRecord merged_font(const formulon::FontRecord& current, const formulon::FontRecord& normal,
                                 formulon::ExcelLocale locale, const fm_font_patch_t& p) {
  formulon::FontRecord out = current;
  if (patch_op_is_set(p.name_op)) {
    out.name = p.name;
    if (!patch_op_is_set(p.scheme_op)) {
      out.scheme = 0U;
    }
    if (out.name != current.name && !states(p.family_op) && !states(p.charset_op)) {
      complete_renamed_font(&out, normal, locale);
    }
  } else if (p.name_op == FM_PATCH_OP_CLEAR) {
    out.name = normal.name;
  }
  if (patch_op_is_set(p.size_pt_op)) {
    out.size = p.size_pt;
  } else if (p.size_pt_op == FM_PATCH_OP_CLEAR) {
    out.size = normal.size;
  }
  out.has_size = true;
  apply_toggle(p.bold_op, p.bold, &out.has_bold, &out.bold);
  apply_toggle(p.italic_op, p.italic, &out.has_italic, &out.italic);
  apply_toggle(p.strike_op, p.strike, &out.has_strike, &out.strike);
  apply_toggle(p.outline_op, p.outline, &out.has_outline, &out.outline);
  apply_toggle(p.shadow_op, p.shadow, &out.has_shadow, &out.shadow);
  apply_toggle(p.condense_op, p.condense, &out.has_condense, &out.condense);
  apply_toggle(p.extend_op, p.extend, &out.has_extend, &out.extend);
  if (patch_op_is_set(p.underline_op)) {
    out.underline = static_cast<std::uint8_t>(p.underline);
  }
  if (patch_op_is_set(p.vert_align_op)) {
    out.vert_align = static_cast<std::uint8_t>(p.vert_align);
  }
  // A zero family or charset is the absent value: Excel drops it on save.
  if (patch_op_is_set(p.family_op)) {
    out.has_family = p.family != 0;
    out.family = static_cast<std::uint8_t>(p.family);
  } else if (p.family_op == FM_PATCH_OP_CLEAR) {
    out.has_family = false;
    out.family = 0U;
  }
  if (patch_op_is_set(p.charset_op)) {
    out.has_charset = p.charset != 0;
    out.charset = static_cast<std::uint8_t>(p.charset);
  } else if (p.charset_op == FM_PATCH_OP_CLEAR) {
    out.has_charset = false;
    out.charset = 0U;
  }
  if (patch_op_is_set(p.scheme_op)) {
    out.scheme = static_cast<std::uint8_t>(p.scheme);
  }
  if (patch_op_is_set(p.color_op)) {
    out.color = color_from_c(p.color, &out.color_argb);
  } else if (p.color_op == FM_PATCH_OP_CLEAR) {
    out.color = color_from_c(fm_color_t{}, &out.color_argb);
  }
  return out;
}

formulon::FillRecord merged_fill(const formulon::FillRecord& current, const fm_fill_patch_t& p) {
  formulon::FillRecord out = current;
  out.pattern_stated = true;
  // Any change to a fill drops a gradient unless the patch sets one.
  out.has_gradient = false;
  out.gradient = formulon::GradientFill{};
  if (patch_op_is_set(p.pattern_op)) {
    out.pattern = static_cast<std::uint8_t>(p.pattern);
  }
  if (patch_op_is_set(p.foreground_op)) {
    out.fg = color_from_c(p.foreground, &out.fg_argb);
  }
  if (patch_op_is_set(p.background_op)) {
    out.bg = color_from_c(p.background, &out.bg_argb);
  }
  const bool colored = patch_op_is_set(p.foreground_op) || patch_op_is_set(p.background_op);
  if (colored && !patch_op_is_set(p.pattern_op) && out.pattern == 0U) {
    out.pattern = 1U;
  }
  if (patch_op_is_set(p.gradient_op)) {
    // The gradient's own pattern and colours do not exist; `fill_from_c` yields the canonical gradient record.
    out = fill_from_c(gradient_fill_of(p));
  }
  return out;
}

void merge_side(formulon::BorderSide* side, const fm_border_side_patch_t& p) {
  if (patch_op_is_set(p.style_op)) {
    side->style = static_cast<std::uint8_t>(p.style);
  }
  if (patch_op_is_set(p.color_op)) {
    side->color = color_from_c(p.color, &side->color_argb);
  }
}

formulon::BorderRecord merged_border(const formulon::BorderRecord& current, const fm_border_patch_t& p) {
  formulon::BorderRecord out = current;
  merge_side(&out.left, p.left);
  merge_side(&out.right, p.right);
  merge_side(&out.top, p.top);
  merge_side(&out.bottom, p.bottom);
  merge_side(&out.diagonal, p.diagonal);
  if (patch_op_is_set(p.diagonal_up_op)) {
    out.diagonal_up = p.diagonal_up != 0;
  }
  if (patch_op_is_set(p.diagonal_down_op)) {
    out.diagonal_down = p.diagonal_down != 0;
  }
  return out;
}

// Whether `xf` states an alignment attribute; an empty `<alignment/>` states none.
bool states_alignment_attribute(formulon::CellXf xf) noexcept {
  xf.has_alignment = false;
  return formulon::HasAlignment(xf);
}

// SET states an attribute; CLEAR returns it to omitted and its value to `absent`, the schema default.
template <typename T, typename V>
void apply_stated_op(fm_patch_op_t op, V value, T absent, bool* has, T* field) noexcept {
  if (patch_op_is_set(op)) {
    *has = true;
    *field = static_cast<T>(value);
  } else if (op == FM_PATCH_OP_CLEAR) {
    *has = false;
    *field = absent;
  }
}

// A clear that leaves no stated attribute drops the `<alignment>` element; an empty one the patch only clears
// stays.
void merge_alignment(formulon::CellXf* xf, const fm_alignment_patch_t& p) {
  const bool had_element = formulon::HasAlignment(*xf);
  const bool stated_before = states_alignment_attribute(*xf);
  apply_stated_op<std::uint8_t>(p.horizontal_op, p.horizontal, 0U, &xf->has_horizontal_align, &xf->horizontal_align);
  apply_stated_op<std::uint8_t>(p.vertical_op, p.vertical, 2U, &xf->has_vertical_align, &xf->vertical_align);
  apply_toggle(p.wrap_text_op, p.wrap_text, &xf->has_wrap_text, &xf->wrap_text);
  apply_toggle(p.shrink_to_fit_op, p.shrink_to_fit, &xf->has_shrink_to_fit, &xf->shrink_to_fit);
  apply_stated_op<std::uint32_t>(p.indent_op, p.indent, 0U, &xf->has_indent, &xf->indent);
  apply_stated_op<std::uint32_t>(p.text_rotation_op, p.text_rotation, 0U, &xf->has_text_rotation, &xf->text_rotation);
  apply_stated_op<std::uint32_t>(p.reading_order_op, p.reading_order, 0U, &xf->has_reading_order, &xf->reading_order);
  apply_toggle(p.justify_last_line_op, p.justify_last_line, &xf->has_justify_last_line, &xf->justify_last_line);
  apply_stated_op<std::int32_t>(p.relative_indent_op, p.relative_indent, 0, &xf->has_relative_indent,
                                &xf->relative_indent);
  const bool stated_after = states_alignment_attribute(*xf);
  xf->has_alignment = stated_after || (had_element && !stated_before);
}

// Whether `xf` states a protection attribute; an empty `<protection/>` states none.
bool states_protection_attribute(formulon::CellXf xf) noexcept {
  xf.has_protection = true;
  return formulon::HasLocked(xf) || formulon::HasHidden(xf);
}

// A clear that leaves no stated attribute drops the `<protection>` element; an empty one the patch only clears
// stays.
void merge_protection(formulon::CellXf* xf, const fm_cell_protection_patch_t& p) {
  const bool had_element = xf->has_protection;
  const bool stated_before = had_element && states_protection_attribute(*xf);
  apply_stated_op<bool>(p.locked_op, p.locked, true, &xf->has_locked, &xf->locked);
  apply_stated_op<bool>(p.hidden_op, p.hidden, false, &xf->has_hidden, &xf->hidden);
  const bool stated_after = states_protection_attribute(*xf);
  xf->has_protection = stated_after || (had_element && !stated_before);
}

// `table[index]`, or a default record for an index past the table (a package that left the table short).
template <typename Record>
Record record_or_default(const std::vector<Record>& table, std::uint32_t index) {
  return index < table.size() ? table[index] : Record{};
}

// A rotation outside the settable range restates a held value only when every xf the range resolves to holds it,
// which leaves the field unchanged on every cell.
fm_status_t check_text_rotation(const fm_alignment_patch_t& p, const formulon::StylesTable& styles,
                                const std::vector<std::uint32_t>& bases) {
  const std::int32_t rotation = p.text_rotation;
  if (!patch_op_is_set(p.text_rotation_op) || (rotation >= 0 && rotation <= kMaxTextRotation) ||
      rotation == kVerticalTextRotation) {
    return 0;
  }
  const bool held = std::all_of(bases.begin(), bases.end(), [&](std::uint32_t base) {
    const formulon::CellXf xf = record_or_default(styles.cell_xfs, base);
    return xf.has_text_rotation && is_held_setting(rotation, xf.text_rotation);
  });
  if (held) {
    return 0;
  }
  return invalid_argument("alignment.text_rotation must be in 0..180 or 255",
                          "text_rotation=" + std::to_string(rotation));
}

// A non-finite gradient number restates a held one only when every xf the range resolves to holds it.
fm_status_t check_gradient(const fm_fill_patch_t& p, const formulon::StylesTable& styles,
                           const std::vector<std::uint32_t>& bases) {
  if (!patch_op_is_set(p.gradient_op)) {
    return 0;
  }
  HeldFills held;
  held.records.reserve(bases.size());
  for (const std::uint32_t base : bases) {
    const std::uint32_t index = record_or_default(styles.cell_xfs, base).fill_index;
    held.records.push_back(index < styles.fills.size() ? &styles.fills[index] : nullptr);
  }
  return validate(gradient_fill_of(p), "fill", held);
}

}  // namespace

extern "C" fm_status_t fm_sheet_update_cell_format(fm_workbook_t* wb, size_t sheet_index, const fm_cell_rect_t* range,
                                                   const fm_cell_format_patch_t* patch) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {range, patch}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*patch); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet_rect(*range, "range"); rc != 0) {
    return rc;
  }
  if (auto rc = check_patch_op(patch->number_format_op, "number_format", false); rc != 0) {
    return rc;
  }
  if (patch_op_is_set(patch->number_format_op)) {
    if (patch->number_format == nullptr) {
      return null_field("number_format");
    }
    if (patch->number_format[0] == '\0') {
      return invalid_argument("number_format must not be empty", "number_format=");
    }
    if (auto rc = check_utf8(patch->number_format, "field", "number_format"); rc != 0) {
      return rc;
    }
  }
  if (auto rc = validate_font(patch->font); rc != 0) {
    return rc;
  }
  if (auto rc = validate_fill(patch->fill); rc != 0) {
    return rc;
  }
  if (auto rc = validate_border(patch->border); rc != 0) {
    return rc;
  }
  if (auto rc = validate_alignment(patch->alignment); rc != 0) {
    return rc;
  }
  if (auto rc = validate_protection(patch->protection); rc != 0) {
    return rc;
  }

  const bool number_format = states(patch->number_format_op);
  const bool font = states_any(patch->font);
  const bool fill = states_any(patch->fill);
  const bool border = states_any(patch->border);
  const bool alignment = states_any(patch->alignment);
  const bool protection = states_any(patch->protection);
  if (!number_format && !font && !fill && !border && !alignment && !protection) {
    return 0;
  }

  const formulon::StyleRect rect{range->first_row, range->first_col, range->last_row, range->last_col};
  RETURN_IF_ERROR_WITH(formulon::check_styled_range_area(rect), set_last_error);
  ASSIGN_OR_RETURN_WITH(auto bases, wb->workbook().range_style_bases(sheet_index, rect), set_last_error);
  if (auto rc = check_text_rotation(patch->alignment, wb->workbook().styles(), bases); rc != 0) {
    return rc;
  }
  if (auto rc = check_gradient(patch->fill, wb->workbook().styles(), bases); rc != 0) {
    return rc;
  }

  // The number format is the one step that can still fail; the tables below only grow.
  std::uint32_t num_fmt_id = 0;
  if (number_format) {
    const std::string code = patch->number_format;
    if (code != "General") {
      if (auto rc = add_num_fmt_code(wb->workbook(), code, "number_format", &num_fmt_id); rc != 0) {
        return rc;
      }
    }
  }

  formulon::StylesTable& styles = wb->workbook().mutable_styles();
  ensure_default_cell_xf(styles);
  const formulon::FontRecord normal = styles.fonts[0];
  const formulon::ExcelLocale locale = wb->workbook().excel_profile().locale;
  std::vector<formulon::XfRemap> map;
  map.reserve(bases.size());
  for (const std::uint32_t base : bases) {
    formulon::CellXf xf = record_or_default(styles.cell_xfs, base);
    if (number_format) {
      xf.apply_number_format = true;
      xf.num_fmt_id = static_cast<std::uint16_t>(num_fmt_id);
    }
    if (font) {
      xf.apply_font = true;
      formulon::FontRecord merged =
          merged_font(record_or_default(styles.fonts, xf.font_index), normal, locale, patch->font);
      if (patch_op_is_set(patch->font.scheme_op)) {
        formulon::io::resolve_scheme_font_name(merged, wb->workbook());
      }
      xf.font_index = find_or_append_record(styles.fonts, std::move(merged), &font_key);
    }
    if (fill) {
      xf.apply_fill = true;
      xf.fill_index = find_or_append_record(
          styles.fills, merged_fill(record_or_default(styles.fills, xf.fill_index), patch->fill), &fill_key);
    }
    if (border) {
      xf.apply_border = true;
      xf.border_index = find_or_append_record(
          styles.borders, merged_border(record_or_default(styles.borders, xf.border_index), patch->border),
          &border_key);
    }
    if (alignment) {
      // A patch that only clears alignment leaves `applyAlignment` as it is.
      xf.apply_alignment = xf.apply_alignment || sets_any(patch->alignment);
      merge_alignment(&xf, patch->alignment);
    }
    if (protection) {
      // A patch that only clears protection leaves `applyProtection` as it is.
      xf.apply_protection = xf.apply_protection || sets_any(patch->protection);
      merge_protection(&xf, patch->protection);
    }
    map.push_back({base, formulon::intern_cell_xf(styles, std::move(xf))});
  }
  return finish_status(wb->workbook().remap_range_style(sheet_index, rect, std::move(map)));
}
