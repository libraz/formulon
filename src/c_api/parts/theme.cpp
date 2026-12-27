//
// C ABI - workbook theme, colour resolution and effective cell style.

#include "theme.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <vector>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "c_api/parts/struct_v1_sizes.h"
#include "color_resolve.h"
#include "sheet.h"
#include "style_resolve.h"
#include "styles.h"
#include "utils/error.h"
#include "utils/status_macros.h"
#include "workbook.h"

using formulon::c_api::parts::begin_counted_edit;
using formulon::c_api::parts::check_cell_coord;
using formulon::c_api::parts::check_color_kind;
using formulon::c_api::parts::check_enum_domain;
using formulon::c_api::parts::check_finite;
using formulon::c_api::parts::check_index;
using formulon::c_api::parts::check_record_size;
using formulon::c_api::parts::check_sheet;
using formulon::c_api::parts::check_utf8;
using formulon::c_api::parts::check_wb_pointers;
using formulon::c_api::parts::clear_last_error;
using formulon::c_api::parts::copy_owned_bytes;
using formulon::c_api::parts::finish_counted_edit;
using formulon::c_api::parts::finish_status;
using formulon::c_api::parts::fresh_read_scratch;
using formulon::c_api::parts::invalid_argument;
using formulon::c_api::parts::null_argument;
using formulon::c_api::parts::publish_scratch;
using formulon::c_api::parts::reset_record;
using formulon::c_api::parts::resolve_num_fmt_code;
using formulon::c_api::parts::set_last_error;
using formulon::c_api::parts::SheetUse;
using formulon::c_api::parts::store_cstr;
using formulon::c_api::parts::TextStore;

namespace {

static_assert(sizeof(fm_theme_colors_t::argb) / sizeof(fm_theme_colors_t::argb[0]) == formulon::kThemeColorCount,
              "fm_theme_colors_t must carry every scheme colour");
static_assert(FM_COLOR_CONTEXT_FONT == static_cast<int>(formulon::ColorContext::kFont), "colour context drift");
static_assert(FM_COLOR_CONTEXT_FILL_FOREGROUND == static_cast<int>(formulon::ColorContext::kFillForeground),
              "colour context drift");
static_assert(FM_COLOR_CONTEXT_FILL_BACKGROUND == static_cast<int>(formulon::ColorContext::kFillBackground),
              "colour context drift");
static_assert(FM_COLOR_CONTEXT_BORDER == static_cast<int>(formulon::ColorContext::kBorder), "colour context drift");
static_assert(FM_COLOR_RESOLUTION_EXACT == static_cast<int>(formulon::ColorResolution::kExact),
              "colour resolution drift");
static_assert(FM_COLOR_RESOLUTION_DEFAULT_THEME == static_cast<int>(formulon::ColorResolution::kDefaultTheme),
              "colour resolution drift");
static_assert(FM_COLOR_RESOLUTION_INDEX_OUT_OF_RANGE == static_cast<int>(formulon::ColorResolution::kIndexOutOfRange),
              "colour resolution drift");
static_assert(FM_COLOR_RESOLUTION_THEME_UNPARSEABLE == static_cast<int>(formulon::ColorResolution::kThemeUnparseable),
              "colour resolution drift");
static_assert(FM_COLOR_RESOLUTION_AUTO_CONTEXT == static_cast<int>(formulon::ColorResolution::kAutoContext),
              "colour resolution drift");
static_assert(FM_EFFECTIVE_STYLE_SOURCE_CELL == static_cast<int>(formulon::StyleSource::kCell), "style source drift");
static_assert(FM_EFFECTIVE_STYLE_SOURCE_ROW == static_cast<int>(formulon::StyleSource::kRow), "style source drift");
static_assert(FM_EFFECTIVE_STYLE_SOURCE_COLUMN == static_cast<int>(formulon::StyleSource::kColumn),
              "style source drift");
static_assert(FM_EFFECTIVE_STYLE_SOURCE_DEFAULT == static_cast<int>(formulon::StyleSource::kDefault),
              "style source drift");
static_assert(FM_THEME_SOURCE_PART == static_cast<int>(formulon::ThemeSource::kPart), "theme source drift");
static_assert(FM_THEME_SOURCE_DEFAULT == static_cast<int>(formulon::ThemeSource::kDefault), "theme source drift");
static_assert(FM_THEME_SOURCE_UNPARSEABLE == static_cast<int>(formulon::ThemeSource::kUnparseable),
              "theme source drift");

// The script-font calls name a font set; `FM_FONT_SCHEME_NONE` names none.
fm_status_t check_font_set(int32_t scheme) {
  if (scheme != FM_FONT_SCHEME_MAJOR && scheme != FM_FONT_SCHEME_MINOR) {
    return invalid_argument(("scheme " + std::to_string(scheme) + " is not a FontScheme").c_str(),
                            "scheme=" + std::to_string(scheme));
  }
  return 0;
}

}  // namespace

extern "C" fm_status_t fm_workbook_get_theme_colors(const fm_workbook_t* wb, fm_theme_colors_t* out,
                                                    int32_t* out_source) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out, out_source}); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*out); rc != 0) {
    return rc;
  }
  const formulon::LoadedTheme loaded = wb->workbook().load_theme();
  for (std::size_t i = 0; i < formulon::kThemeColorCount; ++i) {
    out->argb[i] = loaded.theme.colors[i];
  }
  *out_source = static_cast<int32_t>(loaded.source);
  return 0;
}

extern "C" fm_status_t fm_workbook_set_theme_colors(fm_workbook_t* wb, const fm_theme_colors_t* colors) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {colors}); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*colors); rc != 0) {
    return rc;
  }
  formulon::ThemeColors model{};
  for (std::size_t i = 0; i < formulon::kThemeColorCount; ++i) {
    model[i] = colors->argb[i];
  }
  return finish_status(wb->workbook().set_theme_colors(model));
}

extern "C" fm_status_t fm_workbook_get_theme_fonts(const fm_workbook_t* wb, fm_theme_fonts_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out}); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*out); rc != 0) {
    return rc;
  }
  formulon::ThemeFonts fonts = wb->workbook().load_theme().theme.fonts;
  TextStore& store = fresh_read_scratch(wb);
  out->major_latin = store_cstr(store, fonts.major_latin);
  out->major_east_asian = store_cstr(store, fonts.major_ea);
  out->minor_latin = store_cstr(store, fonts.minor_latin);
  out->minor_east_asian = store_cstr(store, fonts.minor_ea);
  return 0;
}

extern "C" fm_status_t fm_workbook_set_theme_fonts(fm_workbook_t* wb, const fm_theme_fonts_t* fonts) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {fonts}); rc != 0) {
    return rc;
  }
  if (fonts->major_latin == nullptr || fonts->major_east_asian == nullptr || fonts->minor_latin == nullptr ||
      fonts->minor_east_asian == nullptr) {
    return null_argument();
  }
  if (auto rc = check_record_size(*fonts); rc != 0) {
    return rc;
  }
  if (auto rc = check_utf8({fonts->major_latin, fonts->major_east_asian, fonts->minor_latin, fonts->minor_east_asian});
      rc != 0) {
    return rc;
  }
  formulon::ThemeFonts model;
  model.major_latin = fonts->major_latin;
  model.major_ea = fonts->major_east_asian;
  model.minor_latin = fonts->minor_latin;
  model.minor_ea = fonts->minor_east_asian;
  if (auto rc = finish_status(wb->workbook().check_set_theme_fonts()); rc != 0) {
    return rc;
  }
  // Only a face change reaches formulas, so writing the current faces settles nothing.
  const formulon::ThemeFonts current = wb->workbook().load_theme().theme.fonts;
  const bool same = current.major_latin == model.major_latin && current.major_ea == model.major_ea &&
                    current.minor_latin == model.minor_latin && current.minor_ea == model.minor_ea;
  if (const fm_status_t gate =
          begin_counted_edit(wb, same ? formulon::EditSettle::kNever : formulon::EditSettle::kWhenCounting);
      gate != 0) {
    return gate;
  }
  const fm_status_t applied = finish_status(wb->workbook().set_theme_fonts(model));
  return finish_counted_edit(wb, applied, {1U, true});
}

extern "C" fm_status_t fm_workbook_get_theme_script_font_count(const fm_workbook_t* wb, int32_t scheme,
                                                               size_t* out_count) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_count}); rc != 0) {
    return rc;
  }
  if (auto rc = check_font_set(scheme); rc != 0) {
    return rc;
  }
  const bool major = scheme == FM_FONT_SCHEME_MAJOR;
  const formulon::LoadedTheme loaded = wb->workbook().load_theme();
  *out_count = (major ? loaded.theme.major_scripts : loaded.theme.minor_scripts).size();
  return 0;
}

extern "C" fm_status_t fm_workbook_get_theme_script_font_at(const fm_workbook_t* wb, int32_t scheme, size_t idx,
                                                            const char** out_script, const char** out_typeface) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_script, out_typeface}); rc != 0) {
    return rc;
  }
  if (auto rc = check_font_set(scheme); rc != 0) {
    return rc;
  }
  const bool major = scheme == FM_FONT_SCHEME_MAJOR;
  const formulon::LoadedTheme loaded = wb->workbook().load_theme();
  const std::vector<formulon::ThemeScriptFont>& scripts =
      major ? loaded.theme.major_scripts : loaded.theme.minor_scripts;
  if (auto rc = check_index(idx, scripts.size(), "index"); rc != 0) {
    return rc;
  }
  TextStore& store = fresh_read_scratch(wb);
  *out_script = store_cstr(store, scripts[idx].script);
  *out_typeface = store_cstr(store, scripts[idx].typeface);
  return 0;
}

extern "C" fm_status_t fm_workbook_get_theme_script_font(const fm_workbook_t* wb, int32_t scheme, const char* script,
                                                         int32_t* out_present, const char** out_typeface) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {script, out_present, out_typeface}); rc != 0) {
    return rc;
  }
  if (auto rc = check_font_set(scheme); rc != 0) {
    return rc;
  }
  const bool major = scheme == FM_FONT_SCHEME_MAJOR;
  if (auto rc = check_utf8({script}); rc != 0) {
    return rc;
  }
  *out_present = 0;
  *out_typeface = nullptr;
  const formulon::LoadedTheme loaded = wb->workbook().load_theme();
  for (const formulon::ThemeScriptFont& entry : major ? loaded.theme.major_scripts : loaded.theme.minor_scripts) {
    if (entry.script == script) {
      *out_typeface = publish_scratch(wb, entry.typeface);
      *out_present = 1;
      return 0;
    }
  }
  return 0;
}

extern "C" fm_status_t fm_workbook_set_theme_script_font(fm_workbook_t* wb, int32_t scheme, const char* script,
                                                         const char* typeface) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {script, typeface}); rc != 0) {
    return rc;
  }
  if (auto rc = check_font_set(scheme); rc != 0) {
    return rc;
  }
  const bool major = scheme == FM_FONT_SCHEME_MAJOR;
  if (auto rc = check_utf8({script, typeface}); rc != 0) {
    return rc;
  }
  if (auto rc = finish_status(wb->workbook().check_set_theme_script_font(major, script, typeface)); rc != 0) {
    return rc;
  }
  // Only a face change reaches formulas, so writing the current face settles nothing.
  const formulon::LoadedTheme loaded = wb->workbook().load_theme();
  const auto& scripts = major ? loaded.theme.major_scripts : loaded.theme.minor_scripts;
  const bool same = std::any_of(scripts.begin(), scripts.end(), [&](const formulon::ThemeScriptFont& entry) {
    return entry.script == script && entry.typeface == typeface;
  });
  if (const fm_status_t gate =
          begin_counted_edit(wb, same ? formulon::EditSettle::kNever : formulon::EditSettle::kWhenCounting);
      gate != 0) {
    return gate;
  }
  const fm_status_t applied = finish_status(wb->workbook().set_theme_script_font(major, script, typeface));
  return finish_counted_edit(wb, applied, {1U, true});
}

extern "C" fm_status_t fm_workbook_reset_theme(fm_workbook_t* wb) {
  clear_last_error();
  if (wb == nullptr) {
    return null_argument("wb");
  }
  // A workbook without a theme part keeps the default theme.
  const bool keep = wb->workbook().load_theme().source == formulon::ThemeSource::kDefault;
  if (const fm_status_t gate =
          begin_counted_edit(wb, keep ? formulon::EditSettle::kNever : formulon::EditSettle::kWhenCounting);
      gate != 0) {
    return gate;
  }
  const fm_status_t applied = finish_status(wb->workbook().reset_theme());
  return finish_counted_edit(wb, applied, {1U, true});
}

extern "C" fm_status_t fm_workbook_apply_theme(fm_workbook_t* wb, const uint8_t* bytes, size_t len) {
  clear_last_error();
  if (wb == nullptr) {
    return null_argument("wb");
  }
  if (bytes == nullptr) {
    return null_argument("bytes");
  }
  if (len == 0) {
    return invalid_argument("bytes must not be empty", "len=0");
  }
  if (auto rc = finish_status(wb->workbook().check_apply_theme(bytes, len)); rc != 0) {
    return rc;
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied = finish_status(wb->workbook().apply_theme(bytes, len));
  return finish_counted_edit(wb, applied, {1U, true});
}

extern "C" fm_status_t fm_workbook_save_theme(const fm_workbook_t* wb, uint8_t** out_bytes, size_t* out_len) {
  clear_last_error();
  if (out_bytes != nullptr) {
    *out_bytes = nullptr;
  }
  if (out_len != nullptr) {
    *out_len = 0;
  }
  if (auto rc = check_wb_pointers(wb, {out_bytes, out_len}); rc != 0) {
    return rc;
  }
  ASSIGN_OR_RETURN_WITH(auto result, wb->workbook().save_theme(), set_last_error);
  copy_owned_bytes(result, out_bytes, out_len);
  return 0;
}

extern "C" fm_status_t fm_workbook_resolve_color(const fm_workbook_t* wb, const fm_color_t* spec, int32_t context,
                                                 uint32_t* out_argb, int32_t* out_resolution) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {spec, out_argb, out_resolution}); rc != 0) {
    return rc;
  }
  if (auto rc = check_enum_domain(context, 0, static_cast<std::int64_t>(formulon::ColorContext::kBorder), "context");
      rc != 0) {
    return rc;
  }
  if (auto rc = check_color_kind(*spec, "spec.kind"); rc != 0) {
    return rc;
  }
  formulon::ColorSpec model;
  model.kind = static_cast<formulon::ColorSpec::Kind>(spec->kind);
  model.rgb = spec->argb;
  model.theme = spec->theme;
  model.indexed = spec->indexed;
  if (auto rc = check_finite(spec->tint, "spec.tint"); rc != 0) {
    return rc;
  }
  model.tint = formulon::quantize_tint(spec->tint);
  const formulon::ResolvedColor resolved =
      formulon::resolve_color(wb->workbook(), model, static_cast<formulon::ColorContext>(context));
  *out_argb = resolved.argb;
  *out_resolution = static_cast<int32_t>(resolved.resolution);
  return 0;
}

extern "C" fm_status_t fm_sheet_get_effective_style(const fm_workbook_t* wb, size_t sheet_index, uint32_t row,
                                                    uint32_t col, fm_effective_style_info_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out}); rc != 0) {
    return rc;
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
  const formulon::Workbook& workbook = wb->workbook();
  formulon::EffectiveStyle style = formulon::effective_style(workbook, workbook.sheet(sheet_index), row, col);
  reset_record(out);
  out->xf_index = style.xf_index;
  out->source = static_cast<int32_t>(style.source);
  out->font_index = style.font_index;
  out->fill_index = style.fill_index;
  out->border_index = style.border_index;
  out->font_argb = style.font_color.argb;
  out->font_resolution = static_cast<int32_t>(style.font_color.resolution);
  out->fill_foreground_argb = style.fill_foreground.argb;
  out->fill_foreground_resolution = static_cast<int32_t>(style.fill_foreground.resolution);
  out->fill_background_argb = style.fill_background.argb;
  out->fill_background_resolution = static_cast<int32_t>(style.fill_background.resolution);
  for (std::size_t i = 0; i < style.border_colors.size(); ++i) {
    out->border_argb[i] = style.border_colors[i].argb;
    out->border_resolution[i] = static_cast<int32_t>(style.border_colors[i].resolution);
  }
  out->locked = style.locked ? 1 : 0;
  out->hidden = style.hidden ? 1 : 0;
  // The code reads back as a cell's number format does; `style.num_fmt_code` is the one it renders with.
  const formulon::StylesTable& styles = workbook.styles();
  const std::optional<std::string_view> code =
      resolve_num_fmt_code(workbook, styles.cell_xfs.empty() ? 0U : styles.cell_xfs[style.xf_index].num_fmt_id);
  out->number_format = publish_scratch(wb, code.has_value() ? std::string(*code) : std::string("General"));
  return 0;
}
