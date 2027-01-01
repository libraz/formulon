#include "io/package_reader_common.h"

#include <algorithm>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <unordered_set>
#include <utility>

#include "column_width.h"
#include "external_link.h"
#include "font_completion.h"
#include "io/dynamic_array_formula.h"
#include "io/num_fmt_narrow.h"
#include "io/ooxml/package_validator.h"
#include "io/ooxml_defs.h"
#include "io/sheet_phonetic.h"
#include "io/theme_part.h"
#include "io/threaded_comments_io.h"
#include "row_cells.h"
#include "sheet_layout_edit.h"
#include "styles.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/heap_budget.h"
#include "utils/status_macros.h"

namespace formulon {
namespace io {

void mark_sheet_dynamic_arrays(
    Workbook& wb, std::size_t sheet_index, std::uint32_t dynamic_array_entry,
    const std::vector<std::tuple<std::uint32_t, std::uint32_t, std::uint32_t>>& cell_metadata) {
  std::unordered_set<std::uint64_t> marked;
  for (const auto& [row, col, entry] : cell_metadata) {
    if (dynamic_array_entry != 0U && entry == dynamic_array_entry) {
      marked.insert(dynamic_array_cell_key(row, col));
    }
  }
  wb.apply_loaded_dynamic_array_marks(sheet_index, marked);
}

void mark_model_derived_parts(const Workbook& wb, std::vector<PassthroughPart>& parts) {
  std::unordered_set<std::string> derived;
  for (const ExternalLinkRecord& link : wb.external_links()) {
    if (link.kind == ExternalLinkRecord::Kind::kExternalBook && !link.part_path.empty()) {
      derived.insert(link.part_path);
      derived.insert(ooxml::rels_path_for_part(link.part_path));
    }
  }
  for (std::size_t s = 0; s < wb.sheet_count(); ++s) {
    const Sheet& sheet = wb.sheet(s);
    if (!sheet.comment_vml_path().empty()) {
      derived.insert(sheet.comment_vml_path());
    }
    for (const UnknownRelationship& rel : sheet.unknown_relationships()) {
      if (rel.type == kRelBinaryIndex && !rel.target_external) {
        derived.insert(rel.target);
      }
    }
  }
  for (PassthroughPart& part : parts) {
    if (derived.count(part.path) != 0U) {
      part.retained_origin = PassthroughPart::RetainedOrigin::kDerivedFromModel;
    }
  }
}

Expected<void, Error> consume_persons_part(const ZipReader& zip, Workbook& wb,
                                           std::unordered_set<std::string>& consumed_parts,
                                           std::vector<UnknownRelationship>& unknown_rels) {
  for (auto it = unknown_rels.begin(); it != unknown_rels.end(); ++it) {
    if (it->type != kRelPerson || it->target_external || !zip.has_entry(it->target)) {
      continue;
    }
    ASSIGN_OR_RETURN(auto bytes, zip.read_entry(it->target));
    ASSIGN_OR_RETURN(wb.mutable_persons(), read_persons(bytes));
    consumed_parts.insert(it->target);
    unknown_rels.erase(it);
    break;
  }
  return {};
}

Error sheet_add_error(Error error, std::string_view message, std::string context) {
  if (error.code != FormulonErrorCode::kInvalidSheetName && error.code != FormulonErrorCode::kAlreadyExists) {
    return error;
  }
  return make_error(FormulonErrorCode::kIoSheetCorrupt, std::string(message), std::move(context));
}

ExcelProfile load_profile(const Workbook& wb, const ReadOptions& options) {
  return options.profile.value_or(wb.excel_profile());
}

ExcelLocale load_locale(const Workbook& wb, const ReadOptions& options) {
  return load_profile(wb, options).locale;
}

ExcelHost load_host(const Workbook& wb, const ReadOptions& options) {
  return load_profile(wb, options).host;
}

std::uint32_t loaded_cell_xf(const Workbook& wb, std::uint32_t xf_index) {
  const std::size_t count = wb.styles().cell_xfs.size();
  return count != 0U && xf_index >= count ? 0U : xf_index;
}

void complete_loaded_styles(StylesTable& styles, const Workbook& wb, const ReadOptions& options) {
  const ExcelLocale locale = load_locale(wb, options);
  for (FontRecord& font : styles.fonts) {
    complete_font_from_face(font, locale);
  }
  for (std::size_t i = 0; i < styles.num_fmts.size(); ++i) {
    const NumFmtRecord& record = styles.num_fmts[i];
    if (record.loaded && record.format_string_index < styles.num_fmt_strings.size()) {
      std::string& code = styles.num_fmt_strings[record.format_string_index];
      code = narrow_num_fmt_literals(code, locale, NumFmtReading::kLoad);
      num_fmt_spell_read_back(styles, i);
    }
  }
  // Excel discards a custom table style named like a built-in one; tables and pivots keep the name, its dxfs stay.
  std::vector<CustomTableStyle>& table_styles = styles.table_styles.styles;
  table_styles.erase(std::remove_if(table_styles.begin(), table_styles.end(),
                                    [](const CustomTableStyle& style) {
                                      return builtin_style_family(style.name) != BuiltinStyleFamily::kNone;
                                    }),
                     table_styles.end());
}

namespace {

/// Snaps every stated column width to the whole screen pixels it lays out at, as Excel keeps it on open.
void snap_column_widths(Workbook& wb) {
  std::optional<ColumnWidthModel> model;
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    for (ColumnLayout& column : wb.sheet(i).mutable_layout().columns) {
      if (!column.has_width) {
        continue;
      }
      if (!model) {
        model = resolve_column_width_model(wb, wb.excel_profile(), GeometryMode::kDisplay);
      }
      column.width = snap_column_width_chars(column.width, *model);
    }
  }
}

/// Replaces a stated non-custom default row height with the one the profile lays the sheet out at, as Mac Excel
/// keeps it on open.
void lay_out_default_row_heights(Workbook& wb) {
  std::optional<ColumnWidthModel> model;
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    Sheet& sheet = wb.sheet(i);
    SheetFormatDefaults& defaults = sheet.mutable_format_defaults();
    if (!defaults.has_default_row_height || defaults.custom_height) {
      continue;
    }
    if (!model) {
      model = resolve_column_width_model(wb, wb.excel_profile(), GeometryMode::kDisplay);
    }
    defaults.default_row_height = default_row_height_pt(sheet, *model);
  }
}

/// Clears the width of every column whose non-custom width is the sheet default, the width Excel writes on a
/// column that has none of its own. Compared in the 1/256 steps `.xlsb` stores.
void clear_default_column_widths(Workbook& wb) {
  std::optional<ColumnWidthModel> model;
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    Sheet& sheet = wb.sheet(i);
    SheetLayout& layout = sheet.mutable_layout();
    bool cleared = false;
    for (ColumnLayout& column : layout.columns) {
      if (!column.has_width || column.custom_width) {
        continue;
      }
      if (!model) {
        model = resolve_column_width_model(wb, wb.excel_profile(), GeometryMode::kDisplay);
      }
      const double default_width = snap_column_width_chars(default_column_width_chars(sheet, *model), *model);
      if (std::floor(column.width * 256.0) == std::floor(default_width * 256.0)) {
        column.has_width = false;
        column.best_fit = false;
        column.width = 0.0;
        cleared = true;
      }
    }
    if (cleared) {
      drop_stateless_columns(layout);
    }
  }
}

}  // namespace

Expected<void, Error> check_room_for_formula_lists(const Workbook& wb, std::size_t first_sheet) {
  std::uint64_t most = 0U;
  for (std::size_t i = first_sheet; i < wb.sheet_count(); ++i) {
    most = std::max<std::uint64_t>(most, wb.sheet(i).formula_cell_count());
  }
  return check_heap({most * 2U * sizeof(CellAddress)});  // the list doubles as it fills
}

Expected<void, Error> finish_loaded_workbook(Workbook& wb, const ReadOptions& options,
                                             const std::vector<std::vector<CellAddress>>& recalc_marked,
                                             const std::vector<std::vector<CellAddress>>& arrays_without_aca) {
  wb.apply_legacy_implicit_intersections();
  clamp_sheet_phonetic_fonts(wb);
  wb.request_pivot_refresh_on_load();
  if (options.profile.has_value()) {
    wb.assign_loaded_profile(*options.profile);
  }
  resolve_scheme_font_names(wb);
  snap_column_widths(wb);
  lay_out_default_row_heights(wb);
  clear_default_column_widths(wb);
  RETURN_IF_ERROR(wb.apply_loaded_recalc_marks(recalc_marked));
  for (std::size_t sheet_idx = 0; sheet_idx < recalc_marked.size(); ++sheet_idx) {
    const std::unordered_set<CellAddress, CellAddressHash> calculated(arrays_without_aca[sheet_idx].begin(),
                                                                      arrays_without_aca[sheet_idx].end());
    for (const CellAddress& at : recalc_marked[sheet_idx]) {
      if (calculated.count(at) == 0U) {
        wb.sheet(sheet_idx).set_cell_uncalculated_since_entry(at.row, at.col, true);
      }
    }
  }
  return Expected<void, Error>::Ok();
}

}  // namespace io
}  // namespace formulon
