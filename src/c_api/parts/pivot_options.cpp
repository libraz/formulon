//
// C ABI - PivotTable settings: the options record, grand totals, report layout and
// style options. Shared helpers come from `pivot_internal.h`.

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <tuple>
#include <utility>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "c_api/parts/pivot_internal.h"
#include "c_api/parts/struct_v1_sizes.h"
#include "pivot/pivot_table.h"
#include "sheet.h"
#include "utils/error.h"
#include "utils/status_macros.h"
#include "utils/utf8_length.h"
#include "workbook.h"

using formulon::c_api::parts::begin_record;
using formulon::c_api::parts::c_str_or_null;
using formulon::c_api::parts::check_bounded_setting;
using formulon::c_api::parts::check_flag;
using formulon::c_api::parts::check_patch_op;
using formulon::c_api::parts::check_pivot_pointers;
using formulon::c_api::parts::check_record_size;
using formulon::c_api::parts::check_sheet;
using formulon::c_api::parts::check_utf8;
using formulon::c_api::parts::clear_last_error;
using formulon::c_api::parts::finish_status;
using formulon::c_api::parts::fresh_read_scratch;
using formulon::c_api::parts::invalid_argument;
using formulon::c_api::parts::kMaxPivotNameUnits;
using formulon::c_api::parts::new_pivot_style;
using formulon::c_api::parts::null_argument;
using formulon::c_api::parts::null_field;
using formulon::c_api::parts::PivotEdit;
using formulon::c_api::parts::resolve_pivot_checked;
using formulon::c_api::parts::resolve_pivot_mut;
using formulon::c_api::parts::SheetUse;
using formulon::c_api::parts::store_cstr;
using formulon::c_api::parts::store_cstr_or_null;

namespace {

// Largest `indent` and `pageWrap` the options dialog accepts.
// @limit: excel
constexpr std::int32_t kMaxPivotIndent = 126;
// @limit: excel
constexpr std::int32_t kMaxPageWrap = 255;

// A NULL or empty caption is no caption.
std::optional<std::string> optional_text(const char* text) {
  return text != nullptr && text[0] != '\0' ? std::optional<std::string>(text) : std::nullopt;
}

fm_pivot_report_layout_t pivot_layout_to_fm(formulon::pivot::PivotLayout layout) {
  switch (layout) {
    case formulon::pivot::PivotLayout::Tabular:
      return FM_PIVOT_REPORT_LAYOUT_TABULAR;
    case formulon::pivot::PivotLayout::Outline:
      return FM_PIVOT_REPORT_LAYOUT_OUTLINE;
    case formulon::pivot::PivotLayout::Compact:
    default:
      return FM_PIVOT_REPORT_LAYOUT_COMPACT;
  }
}

formulon::pivot::PivotLayout pivot_layout_from_fm(std::int32_t layout) {
  switch (layout) {
    case FM_PIVOT_REPORT_LAYOUT_TABULAR:
      return formulon::pivot::PivotLayout::Tabular;
    case FM_PIVOT_REPORT_LAYOUT_OUTLINE:
      return formulon::pivot::PivotLayout::Outline;
    case FM_PIVOT_REPORT_LAYOUT_COMPACT:
    default:
      return formulon::pivot::PivotLayout::Compact;
  }
}

fm_status_t apply_set_pivot_grand_totals(fm_workbook_t* wb, std::size_t sheet_index, std::size_t pivot_index, bool rows,
                                         bool columns) {
  formulon::pivot::PivotTable* table = nullptr;
  if (fm_status_t rc = resolve_pivot_mut(wb, sheet_index, pivot_index, &table); rc != 0) {
    return rc;
  }
  PivotEdit edit(wb->workbook(), sheet_index, pivot_index, *table);
  table->set_grand_totals(rows, columns);
  return edit.commit();
}

fm_status_t apply_set_pivot_report_layout(fm_workbook_t* wb, std::size_t sheet_index, std::size_t pivot_index,
                                          std::int32_t layout) {
  formulon::pivot::PivotTable* table = nullptr;
  if (fm_status_t rc = resolve_pivot_mut(wb, sheet_index, pivot_index, &table); rc != 0) {
    return rc;
  }
  PivotEdit edit(wb->workbook(), sheet_index, pivot_index, *table);
  table->set_layout(pivot_layout_from_fm(layout));
  return edit.commit();
}

using PivotOptionsPatch = fm_pivot_options_patch_t;
using PivotTableModel = formulon::pivot::PivotTable;

// One boolean option of `fm_pivot_options_patch_t`: its patch members, the model setter and the field name reported.
struct PivotFlagRow {
  fm_patch_op_t PivotOptionsPatch::*op;
  std::int32_t PivotOptionsPatch::*value;
  void (PivotTableModel::*set)(bool);
  const char* field;
};

const PivotFlagRow kPivotFlagRows[] = {
    {&PivotOptionsPatch::show_error_op, &PivotOptionsPatch::show_error, &PivotTableModel::set_show_error, "show_error"},
    {&PivotOptionsPatch::show_missing_op, &PivotOptionsPatch::show_missing, &PivotTableModel::set_show_missing,
     "show_missing"},
    {&PivotOptionsPatch::show_headers_op, &PivotOptionsPatch::show_headers, &PivotTableModel::set_show_headers,
     "show_headers"},
    {&PivotOptionsPatch::show_drill_op, &PivotOptionsPatch::show_drill, &PivotTableModel::set_show_drill, "show_drill"},
    {&PivotOptionsPatch::show_data_tips_op, &PivotOptionsPatch::show_data_tips, &PivotTableModel::set_show_data_tips,
     "show_data_tips"},
    {&PivotOptionsPatch::grid_drop_zones_op, &PivotOptionsPatch::grid_drop_zones, &PivotTableModel::set_grid_drop_zones,
     "grid_drop_zones"},
    {&PivotOptionsPatch::show_empty_row_op, &PivotOptionsPatch::show_empty_row, &PivotTableModel::set_show_empty_row,
     "show_empty_row"},
    {&PivotOptionsPatch::show_empty_column_op, &PivotOptionsPatch::show_empty_column,
     &PivotTableModel::set_show_empty_col, "show_empty_column"},
    {&PivotOptionsPatch::show_data_drop_down_op, &PivotOptionsPatch::show_data_drop_down,
     &PivotTableModel::set_show_data_drop_down, "show_data_drop_down"},
    {&PivotOptionsPatch::print_drill_op, &PivotOptionsPatch::print_drill, &PivotTableModel::set_print_drill,
     "print_drill"},
    {&PivotOptionsPatch::field_print_titles_op, &PivotOptionsPatch::field_print_titles,
     &PivotTableModel::set_field_print_titles, "field_print_titles"},
    {&PivotOptionsPatch::item_print_titles_op, &PivotOptionsPatch::item_print_titles,
     &PivotTableModel::set_item_print_titles, "item_print_titles"},
    {&PivotOptionsPatch::merge_item_op, &PivotOptionsPatch::merge_item, &PivotTableModel::set_merge_item, "merge_item"},
    {&PivotOptionsPatch::page_over_then_down_op, &PivotOptionsPatch::page_over_then_down,
     &PivotTableModel::set_page_over_then_down, "page_over_then_down"},
    {&PivotOptionsPatch::multiple_field_filters_op, &PivotOptionsPatch::multiple_field_filters,
     &PivotTableModel::set_multiple_field_filters, "multiple_field_filters"},
    {&PivotOptionsPatch::preserve_formatting_op, &PivotOptionsPatch::preserve_formatting,
     &PivotTableModel::set_preserve_formatting, "preserve_formatting"},
    {&PivotOptionsPatch::custom_list_sort_op, &PivotOptionsPatch::custom_list_sort,
     &PivotTableModel::set_custom_list_sort, "custom_list_sort"},
    {&PivotOptionsPatch::auto_formatting_op, &PivotOptionsPatch::auto_formatting, &PivotTableModel::set_auto_formatting,
     "auto_formatting"},
    {&PivotOptionsPatch::enable_drill_op, &PivotOptionsPatch::enable_drill, &PivotTableModel::set_enable_drill,
     "enable_drill"},
};

// One clearable string option of `fm_pivot_options_patch_t`. `capped` rows are limited to `kMaxPivotNameUnits` UTF-16
// units; `set` stores the resolved text, where an unset option is `std::nullopt`.
struct PivotTextRow {
  fm_patch_op_t PivotOptionsPatch::*op;
  const char* PivotOptionsPatch::*value;
  bool capped;
  const char* field;
  void (*set)(PivotTableModel&, std::optional<std::string>);
};

const PivotTextRow kPivotTextRows[] = {
    {&PivotOptionsPatch::error_caption_op, &PivotOptionsPatch::error_caption, true, "error_caption",
     [](PivotTableModel& table, std::optional<std::string> text) { table.set_error_caption(std::move(text)); }},
    {&PivotOptionsPatch::missing_caption_op, &PivotOptionsPatch::missing_caption, true, "missing_caption",
     [](PivotTableModel& table, std::optional<std::string> text) { table.set_missing_caption(std::move(text)); }},
    {&PivotOptionsPatch::alt_text_op, &PivotOptionsPatch::alt_text, true, "alt_text",
     [](PivotTableModel& table, std::optional<std::string> text) { table.set_alt_text(text.value_or(std::string())); }},
    {&PivotOptionsPatch::alt_text_summary_op, &PivotOptionsPatch::alt_text_summary, false, "alt_text_summary",
     [](PivotTableModel& table, std::optional<std::string> text) {
       table.set_alt_text_summary(text.value_or(std::string()));
     }},
    {&PivotOptionsPatch::grand_total_caption_op, &PivotOptionsPatch::grand_total_caption, true, "grand_total_caption",
     [](PivotTableModel& table, std::optional<std::string> text) { table.set_grand_total_caption(std::move(text)); }},
};

fm_status_t apply_update_pivot_options(fm_workbook_t* wb, std::size_t sheet_index, std::size_t pivot_index,
                                       const fm_pivot_options_patch_t& o) {
  formulon::pivot::PivotTable* table = nullptr;
  if (fm_status_t rc = resolve_pivot_mut(wb, sheet_index, pivot_index, &table); rc != 0) {
    return rc;
  }
  PivotEdit edit(wb->workbook(), sheet_index, pivot_index, *table);
  for (const PivotFlagRow& flag : kPivotFlagRows) {
    if (o.*flag.op == FM_PATCH_OP_SET) {
      (table->*flag.set)(o.*flag.value != 0);
    }
  }
  // CLEAR and SET of "" both unset a string option.
  for (const PivotTextRow& text : kPivotTextRows) {
    if (o.*text.op != FM_PATCH_OP_KEEP) {
      text.set(*table, o.*text.op == FM_PATCH_OP_SET ? optional_text(o.*text.value) : std::nullopt);
    }
  }
  if (o.indent_op == FM_PATCH_OP_SET && !formulon::c_api::parts::is_held_setting(o.indent, table->indent())) {
    table->set_indent(static_cast<std::uint32_t>(o.indent));
  }
  if (o.page_wrap_op == FM_PATCH_OP_SET && !formulon::c_api::parts::is_held_setting(o.page_wrap, table->page_wrap())) {
    table->set_page_wrap(static_cast<std::uint32_t>(o.page_wrap));
  }
  return edit.commit();
}

// The stored value of a scratch-backed option string: NULL when unset.
const char* option_text(formulon::c_api::parts::TextStore& store, const std::optional<std::string>& text) {
  return text.has_value() ? store_cstr(store, *text) : nullptr;
}

}  // namespace

// ---------------------------------------------------------------------------
// PivotTable settings
// ---------------------------------------------------------------------------

extern "C" fm_status_t fm_sheet_update_pivot_grand_totals(fm_workbook_t* wb, std::size_t sheet_index,
                                                          std::size_t pivot_index,
                                                          const fm_pivot_grand_totals_patch_t* patch) {
  clear_last_error();
  if (auto rc = check_pivot_pointers(wb, {patch}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*patch); rc != 0) {
    return rc;
  }
  formulon::pivot::PivotTable* table = nullptr;
  if (fm_status_t rc = resolve_pivot_checked(wb, sheet_index, pivot_index, &table); rc != 0) {
    return rc;
  }
  // Neither band can be cleared; the whole patch is checked before anything changes.
  if (auto rc = check_patch_op(patch->rows_op, "rows", false); rc != 0) {
    return rc;
  }
  if (auto rc = check_patch_op(patch->columns_op, "columns", false); rc != 0) {
    return rc;
  }
  if (patch->rows_op == FM_PATCH_OP_KEEP && patch->columns_op == FM_PATCH_OP_KEEP) {
    if (fm_status_t gate = formulon::c_api::parts::begin_counted_edit(wb, formulon::EditSettle::kNever); gate != 0) {
      return gate;
    }
    return formulon::c_api::parts::finish_counted_edit(wb, 0, formulon::EditPasses{0, false});
  }
  const bool rows = patch->rows_op == FM_PATCH_OP_SET ? patch->rows != 0 : table->grand_totals_rows();
  const bool columns = patch->columns_op == FM_PATCH_OP_SET ? patch->columns != 0 : table->grand_totals_cols();
  if (fm_status_t gate = formulon::c_api::parts::begin_counted_edit(wb, formulon::EditSettle::kWhenCounting);
      gate != 0) {
    return gate;
  }
  const fm_status_t applied = apply_set_pivot_grand_totals(wb, sheet_index, pivot_index, rows, columns);
  return formulon::c_api::parts::finish_counted_edit(wb, applied, formulon::EditPasses{1, false});
}

extern "C" fm_status_t fm_sheet_update_pivot_style_options(fm_workbook_t* wb, std::size_t sheet_index,
                                                           std::size_t pivot_index,
                                                           const fm_pivot_style_options_patch_t* patch) {
  clear_last_error();
  if (auto rc = check_pivot_pointers(wb, {patch}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*patch); rc != 0) {
    return rc;
  }
  formulon::pivot::PivotTable* table = nullptr;
  if (fm_status_t rc = resolve_pivot_checked(wb, sheet_index, pivot_index, &table); rc != 0) {
    return rc;
  }
  // The whole patch is checked before anything changes.
  if (auto rc = check_patch_op(patch->style_name_op, "style_name", true); rc != 0) {
    return rc;
  }
  if (patch->style_name_op == FM_PATCH_OP_SET) {
    if (patch->style_name == nullptr) {
      return null_field("style_name");
    }
    if (patch->style_name[0] == '\0') {
      return invalid_argument("style_name must not be empty", "style_name=");
    }
    if (auto rc = check_utf8({patch->style_name}); rc != 0) {
      return rc;
    }
  }
  const std::tuple<fm_patch_op_t, std::int32_t, bool formulon::pivot::PivotStyleInfo::*, const char*> toggles[] = {
      {patch->show_row_headers_op, patch->show_row_headers, &formulon::pivot::PivotStyleInfo::show_row_headers,
       "show_row_headers"},
      {patch->show_column_headers_op, patch->show_column_headers, &formulon::pivot::PivotStyleInfo::show_col_headers,
       "show_column_headers"},
      {patch->show_row_stripes_op, patch->show_row_stripes, &formulon::pivot::PivotStyleInfo::show_row_stripes,
       "show_row_stripes"},
      {patch->show_column_stripes_op, patch->show_column_stripes, &formulon::pivot::PivotStyleInfo::show_col_stripes,
       "show_column_stripes"},
      {patch->show_last_column_op, patch->show_last_column, &formulon::pivot::PivotStyleInfo::show_last_column,
       "show_last_column"}};
  bool changes = patch->style_name_op != FM_PATCH_OP_KEEP;
  for (const auto& [op, value, member, field] : toggles) {
    if (auto rc = check_patch_op(op, field, false); rc != 0) {
      return rc;
    }
    if (op == FM_PATCH_OP_SET) {
      if (auto rc = check_flag(value, field); rc != 0) {
        return rc;
      }
      changes = true;
    }
  }
  if (patch->style_name_op == FM_PATCH_OP_SET) {
    if (auto rc = formulon::c_api::parts::finish_status(
            wb->workbook().check_style_kind(patch->style_name, formulon::StyleKind::kPivot));
        rc != 0) {
      return rc;
    }
  }
  if (!changes) {
    return 0;
  }
  formulon::pivot::PivotStyleInfo info =
      table->style_info().has_value() ? *table->style_info() : new_pivot_style(wb->workbook());
  if (patch->style_name_op == FM_PATCH_OP_SET) {
    info.name = patch->style_name;
  } else if (patch->style_name_op == FM_PATCH_OP_CLEAR) {
    info.name.clear();
  }
  for (const auto& [op, value, member, field] : toggles) {
    if (op == FM_PATCH_OP_SET) {
      info.*member = value != 0;
    }
  }
  table->set_style_info(std::move(info));
  return 0;
}

extern "C" fm_status_t fm_sheet_get_pivot_report_layout(const fm_workbook_t* wb, std::size_t sheet_index,
                                                        std::size_t pivot_index, std::int32_t* out_layout) {
  clear_last_error();
  const formulon::pivot::PivotTable* table = nullptr;
  if (auto rc = check_pivot_pointers(wb, {out_layout}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  if (auto rc = resolve_pivot_checked(wb, {out_layout}, sheet_index, pivot_index, &table); rc != 0) {
    return rc;
  }
  *out_layout = pivot_layout_to_fm(table->layout());
  return 0;
}

extern "C" fm_status_t fm_sheet_set_pivot_report_layout(fm_workbook_t* wb, std::size_t sheet_index,
                                                        std::size_t pivot_index, std::int32_t layout) {
  clear_last_error();
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (layout != FM_PIVOT_REPORT_LAYOUT_COMPACT && layout != FM_PIVOT_REPORT_LAYOUT_TABULAR &&
      layout != FM_PIVOT_REPORT_LAYOUT_OUTLINE) {
    return invalid_argument(("layout " + std::to_string(static_cast<int>(layout)) + " is not a ReportLayout").c_str(),
                            "layout=" + std::to_string(static_cast<int>(layout)));
  }
  formulon::pivot::PivotTable* table = nullptr;
  if (fm_status_t rc = resolve_pivot_checked(wb, sheet_index, pivot_index, &table); rc != 0) {
    return rc;
  }
  if (fm_status_t gate = formulon::c_api::parts::begin_counted_edit(wb, formulon::EditSettle::kWhenCounting);
      gate != 0) {
    return gate;
  }
  const fm_status_t applied = apply_set_pivot_report_layout(wb, sheet_index, pivot_index, layout);
  return formulon::c_api::parts::finish_counted_edit(wb, applied, formulon::EditPasses{1, false});
}

extern "C" fm_status_t fm_sheet_get_pivot_grand_totals(const fm_workbook_t* wb, std::size_t sheet_index,
                                                       std::size_t pivot_index, fm_pivot_grand_totals_t* out) {
  clear_last_error();
  const formulon::pivot::PivotTable* table = nullptr;
  if (auto rc = check_pivot_pointers(wb, {out}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  if (auto rc = resolve_pivot_checked(wb, {out}, sheet_index, pivot_index, &table); rc != 0) {
    return rc;
  }
  if (auto rc = begin_record(out); rc != 0) {
    return rc;
  }
  out->rows = table->grand_totals_rows() ? 1 : 0;
  out->columns = table->grand_totals_cols() ? 1 : 0;
  return 0;
}

extern "C" fm_status_t fm_sheet_get_pivot_style_options(const fm_workbook_t* wb, std::size_t sheet_index,
                                                        std::size_t pivot_index, int32_t* out_present,
                                                        fm_pivot_style_options_t* out) {
  clear_last_error();
  const formulon::pivot::PivotTable* table = nullptr;
  if (auto rc = check_pivot_pointers(wb, {out_present, out}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  if (auto rc = resolve_pivot_checked(wb, {out_present, out}, sheet_index, pivot_index, &table); rc != 0) {
    return rc;
  }
  if (auto rc = begin_record(out); rc != 0) {
    return rc;
  }
  *out_present = 0;
  if (const auto& info = table->style_info(); info.has_value()) {
    out->style_name = c_str_or_null(info->name);
    *out_present = 1;
    out->show_row_headers = info->show_row_headers ? 1 : 0;
    out->show_column_headers = info->show_col_headers ? 1 : 0;
    out->show_row_stripes = info->show_row_stripes ? 1 : 0;
    out->show_column_stripes = info->show_col_stripes ? 1 : 0;
    out->show_last_column = info->show_last_column ? 1 : 0;
  }
  return 0;
}

extern "C" fm_status_t fm_sheet_get_pivot_options(const fm_workbook_t* wb, std::size_t sheet_index,
                                                  std::size_t pivot_index, fm_pivot_options_t* out) {
  clear_last_error();
  const formulon::pivot::PivotTable* table = nullptr;
  if (auto rc = check_pivot_pointers(wb, {out}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  if (auto rc = resolve_pivot_checked(wb, {out}, sheet_index, pivot_index, &table); rc != 0) {
    return rc;
  }
  if (auto rc = begin_record(out); rc != 0) {
    return rc;
  }
  formulon::c_api::parts::TextStore& store = fresh_read_scratch(wb);
  out->show_error = table->show_error() ? 1 : 0;
  out->error_caption = option_text(store, table->error_caption());
  out->show_missing = table->show_missing() ? 1 : 0;
  out->missing_caption = option_text(store, table->missing_caption());
  out->show_headers = table->show_headers() ? 1 : 0;
  out->show_drill = table->show_drill() ? 1 : 0;
  out->show_data_tips = table->show_data_tips() ? 1 : 0;
  out->grid_drop_zones = table->grid_drop_zones() ? 1 : 0;
  out->show_empty_row = table->show_empty_row() ? 1 : 0;
  out->show_empty_column = table->show_empty_col() ? 1 : 0;
  out->show_data_drop_down = table->show_data_drop_down() ? 1 : 0;
  out->print_drill = table->print_drill() ? 1 : 0;
  out->field_print_titles = table->field_print_titles() ? 1 : 0;
  out->item_print_titles = table->item_print_titles() ? 1 : 0;
  out->merge_item = table->merge_item() ? 1 : 0;
  out->indent = formulon::c_api::parts::saturate_int32(table->indent());
  out->page_over_then_down = table->page_over_then_down() ? 1 : 0;
  out->page_wrap = formulon::c_api::parts::saturate_int32(table->page_wrap());
  out->multiple_field_filters = table->multiple_field_filters() ? 1 : 0;
  out->preserve_formatting = table->preserve_formatting() ? 1 : 0;
  out->custom_list_sort = table->custom_list_sort() ? 1 : 0;
  out->alt_text = store_cstr_or_null(store, table->alt_text());
  out->alt_text_summary = store_cstr_or_null(store, table->alt_text_summary());
  out->grand_total_caption = option_text(store, table->grand_total_caption());
  out->auto_formatting = table->auto_formatting() ? 1 : 0;
  out->enable_drill = table->enable_drill() ? 1 : 0;
  return 0;
}

extern "C" fm_status_t fm_sheet_update_pivot_options(fm_workbook_t* wb, std::size_t sheet_index,
                                                     std::size_t pivot_index, const fm_pivot_options_patch_t* patch) {
  clear_last_error();
  if (auto rc = check_pivot_pointers(wb, {patch}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*patch); rc != 0) {
    return rc;
  }
  formulon::pivot::PivotTable* table = nullptr;
  if (fm_status_t rc = resolve_pivot_checked(wb, sheet_index, pivot_index, &table); rc != 0) {
    return rc;
  }
  const fm_pivot_options_patch_t& o = *patch;
  // The whole patch is checked before anything changes; only the five strings are clearable.
  bool changes = false;
  for (const PivotFlagRow& flag : kPivotFlagRows) {
    if (auto rc = check_patch_op(o.*flag.op, flag.field, false); rc != 0) {
      return rc;
    }
    changes = changes || o.*flag.op == FM_PATCH_OP_SET;
  }
  for (const PivotTextRow& text : kPivotTextRows) {
    const fm_patch_op_t op = o.*text.op;
    const char* const value = o.*text.value;
    if (auto rc = check_patch_op(op, text.field, true); rc != 0) {
      return rc;
    }
    if (op == FM_PATCH_OP_SET) {
      if (value == nullptr) {
        return null_field(text.field);
      }
      if (auto rc = check_utf8(value, "field", text.field); rc != 0) {
        return rc;
      }
      if (text.capped && formulon::utf16_units_in(value) > kMaxPivotNameUnits) {
        return invalid_argument(
            (std::string(text.field) + " must be at most " + std::to_string(kMaxPivotNameUnits) + " UTF-16 units")
                .c_str());
      }
    }
    changes = changes || op != FM_PATCH_OP_KEEP;
  }
  for (const auto& [op, value, current, max, field] :
       {std::tuple<fm_patch_op_t, std::int32_t, std::uint32_t, std::int32_t, const char*>{
            o.indent_op, o.indent, table->indent(), kMaxPivotIndent, "indent"},
        {o.page_wrap_op, o.page_wrap, table->page_wrap(), kMaxPageWrap, "page_wrap"}}) {
    if (auto rc = check_patch_op(op, field, false); rc != 0) {
      return rc;
    }
    if (op == FM_PATCH_OP_SET) {
      if (auto rc = check_bounded_setting(value, 0, max, current, field); rc != 0) {
        return rc;
      }
      // A held value outside the range restates the stored one and changes nothing.
      changes = changes || (value >= 0 && value <= max);
    }
  }
  if (!changes) {
    if (fm_status_t gate = formulon::c_api::parts::begin_counted_edit(wb, formulon::EditSettle::kNever); gate != 0) {
      return gate;
    }
    return formulon::c_api::parts::finish_counted_edit(wb, 0, formulon::EditPasses{0, false});
  }
  if (fm_status_t gate = formulon::c_api::parts::begin_counted_edit(wb, formulon::EditSettle::kWhenCounting);
      gate != 0) {
    return gate;
  }
  const fm_status_t applied = apply_update_pivot_options(wb, sheet_index, pivot_index, o);
  return formulon::c_api::parts::finish_counted_edit(wb, applied, formulon::EditPasses{1, false});
}
