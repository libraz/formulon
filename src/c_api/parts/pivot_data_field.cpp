//
// C ABI - PivotTable data fields: add, set and clear, and the read-back of
// a data field and of its default name.

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <utility>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "c_api/parts/pivot_internal.h"
#include "c_api/parts/struct_v1_sizes.h"
#include "pivot/calculated.h"
#include "pivot/field_lookup.h"
#include "pivot/field_patch.h"
#include "pivot/filter_engine.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_locale.h"
#include "pivot/pivot_table.h"
#include "sheet.h"
#include "utils/status_macros.h"
#include "workbook.h"

using formulon::c_api::parts::begin_record;
using formulon::c_api::parts::check_enum_domain;
using formulon::c_api::parts::check_flag;
using formulon::c_api::parts::check_index;
using formulon::c_api::parts::check_pivot_pointers;
using formulon::c_api::parts::check_record_size;
using formulon::c_api::parts::check_sheet;
using formulon::c_api::parts::check_utf8;
using formulon::c_api::parts::clear_last_error;
using formulon::c_api::parts::find_cache;
using formulon::c_api::parts::null_argument;
using formulon::c_api::parts::pivot_agg_from_fm;
using formulon::c_api::parts::pivot_count;
using formulon::c_api::parts::pivot_num_fmt_code;
using formulon::c_api::parts::pivot_num_fmt_id_text;
using formulon::c_api::parts::pivot_show_as_from_fm;
using formulon::c_api::parts::PivotEdit;
using formulon::c_api::parts::publish_scratch;
using formulon::c_api::parts::resolve_pivot_checked;
using formulon::c_api::parts::resolve_pivot_mut;
using formulon::c_api::parts::set_last_error;
using formulon::c_api::parts::SheetUse;
using formulon::c_api::parts::text_or_null;
using formulon::c_api::parts::validate;

namespace {

// Stores `spec.number_format`, converted to the numFmtId text the model keeps, into `df`.
fm_status_t store_number_format(formulon::Workbook& workbook, const fm_pivot_data_field_t& spec,
                                formulon::pivot::PivotDataField* df) {
  std::string number_format;
  if (auto rc = pivot_num_fmt_id_text(workbook, spec.number_format, &number_format); rc != 0) {
    return rc;
  }
  df->number_format = std::move(number_format);
  return 0;
}

fm_status_t apply_add_pivot_data_field(fm_workbook_t* wb, std::size_t sheet_index, std::size_t pivot_index,
                                       const fm_pivot_data_field_t& spec, formulon::pivot::PivotDataField df,
                                       std::size_t* out_index) {
  formulon::pivot::PivotTable* table = nullptr;
  if (fm_status_t rc = resolve_pivot_mut(wb, sheet_index, pivot_index, &table); rc != 0) {
    return rc;
  }
  if (auto rc = store_number_format(wb->workbook(), spec, &df); rc != 0) {
    return rc;
  }
  PivotEdit edit(wb->workbook(), sheet_index, pivot_index, *table);
  table->mutable_data_fields().push_back(std::move(df));
  const std::size_t added = table->data_fields().size() - 1U;
  const fm_status_t status = edit.commit();
  if (status == 0) {
    *out_index = added;
  }
  return status;
}

fm_status_t apply_clear_pivot_data_fields(fm_workbook_t* wb, std::size_t sheet_index, std::size_t pivot_index) {
  formulon::pivot::PivotTable* table = nullptr;
  if (fm_status_t rc = resolve_pivot_mut(wb, sheet_index, pivot_index, &table); rc != 0) {
    return rc;
  }
  PivotEdit edit(wb->workbook(), sheet_index, pivot_index, *table);
  formulon::pivot::clear_data_fields(*table);
  return edit.commit();
}

fm_status_t apply_set_pivot_data_field(fm_workbook_t* wb, std::size_t sheet_index, std::size_t pivot_index,
                                       std::size_t data_field_index, const fm_pivot_data_field_t& spec,
                                       formulon::pivot::PivotDataField df) {
  formulon::pivot::PivotTable* table = nullptr;
  if (fm_status_t rc = resolve_pivot_mut(wb, sheet_index, pivot_index, &table); rc != 0) {
    return rc;
  }
  if (auto rc = store_number_format(wb->workbook(), spec, &df); rc != 0) {
    return rc;
  }
  PivotEdit edit(wb->workbook(), sheet_index, pivot_index, *table);
  table->mutable_data_fields()[data_field_index] = std::move(df);
  return edit.commit();
}

}  // namespace

// ---------------------------------------------------------------------------
// PivotTable data fields
// ---------------------------------------------------------------------------

extern "C" fm_status_t fm_sheet_get_pivot_data_field_count(const fm_workbook_t* wb, std::size_t sheet_index,
                                                           std::size_t pivot_index, std::size_t* out_count) {
  clear_last_error();
  if (auto rc = check_pivot_pointers(wb, {out_count}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  return pivot_count(wb, sheet_index, pivot_index, out_count,
                     [](const formulon::pivot::PivotTable& table) { return table.data_fields().size(); });
}

namespace {

// Name Excel gives a new data field of `field_index` under `agg`; `cache` is the
// table's cache, when it has one.
std::string default_data_field_name(const formulon::pivot::PivotTable& table, const formulon::pivot::PivotCache* cache,
                                    formulon::pivot::Aggregation agg, std::size_t field_index,
                                    formulon::ExcelProfile profile, std::optional<std::size_t> exclude) {
  return cache != nullptr ? formulon::pivot::data_field_default_name(table, *cache, agg, field_index, profile, exclude)
                          : formulon::pivot::data_field_display_name(
                                agg, formulon::pivot::pivot_field_display_name(table.fields()[field_index]), profile);
}

// Materialises a `fm_pivot_data_field_t` into a `PivotDataField`.
// The spec is already validated by `validate(*spec, api)` at the entry
// point. `out` is a default-constructed field. `field_index` and a set
// `show_as_base_field` must index `table.fields()`, else the binding error
// is set and the status returned. A NULL name is the one Excel
// gives a new data field (`exclude` being the entry the spec replaces); an empty one is kept as the caption.
// `kPreconditionFailed` for a function the cache's calculated items exclude.
fm_status_t fill_data_field(const formulon::Workbook& workbook, const formulon::pivot::PivotTable& table,
                            const fm_pivot_data_field_t& spec, std::optional<std::size_t> exclude,
                            formulon::pivot::PivotDataField* out) {
  if (auto rc = check_index(spec.field_index, table.fields().size(), "field_index"); rc != 0) {
    return rc;
  }
  if (auto rc = check_flag(spec.has_show_as_base_field, "has_show_as_base_field"); rc != 0) {
    return rc;
  }
  if (auto rc = check_flag(spec.has_show_as_base_item, "has_show_as_base_item"); rc != 0) {
    return rc;
  }
  if (spec.has_show_as_base_field != 0) {
    if (auto rc = check_index(spec.show_as_base_field, table.fields().size(), "show_as_base_field"); rc != 0) {
      return rc;
    }
  }
  out->aggregation = pivot_agg_from_fm(static_cast<fm_pivot_aggregation_t>(spec.aggregation));
  const formulon::pivot::PivotCache* cache = find_cache(workbook, table.pivot_cache_id());
  if (cache != nullptr) {
    RETURN_IF_ERROR_WITH(formulon::pivot::check_aggregation_with_calculated_items(*cache, out->aggregation),
                         set_last_error);
  }
  if (spec.name != nullptr) {
    RETURN_IF_ERROR_WITH(formulon::pivot::check_data_field_name(workbook, table, spec.name,
                                                                exclude.value_or(table.data_fields().size())),
                         set_last_error);
    out->name = spec.name;
  } else {
    out->name =
        default_data_field_name(table, cache, out->aggregation, spec.field_index, workbook.excel_profile(), exclude);
  }
  out->field_index = spec.field_index;
  out->show_as = pivot_show_as_from_fm(static_cast<fm_pivot_show_values_as_t>(spec.show_as));
  if (spec.has_show_as_base_field != 0) {
    out->show_as_base_field = spec.show_as_base_field;
  }
  if (spec.has_show_as_base_item != 0) {
    out->show_as_base_item = spec.show_as_base_item;
  }
  return 0;
}

// Validates `spec`, resolves the table and builds the data field. With
// `replace_index` the index must name an existing data field.
fm_status_t prepare_data_field(fm_workbook_t* wb, std::size_t sheet_index, std::size_t pivot_index,
                               const fm_pivot_data_field_t& spec, std::optional<std::size_t> replace_index,
                               formulon::pivot::PivotTable** table, formulon::pivot::PivotDataField* df) {
  if (auto rc = check_record_size(spec); rc != 0) {
    return rc;
  }
  if (auto rc = validate(spec); rc != 0) {
    return rc;
  }
  if (auto rc = resolve_pivot_mut(wb, sheet_index, pivot_index, table); rc != 0) {
    return rc;
  }
  if (replace_index.has_value()) {
    if (auto rc = check_index(*replace_index, (*table)->data_fields().size(), "data_field_index"); rc != 0) {
      return rc;
    }
  }
  if (spec.number_format != nullptr && spec.number_format[0] != '\0') {
    if (auto rc = check_utf8(spec.number_format, "field=number_format"); rc != 0) {
      return rc;
    }
  }
  return fill_data_field(wb->workbook(), **table, spec, replace_index, df);
}

}  // namespace

extern "C" fm_status_t fm_sheet_add_pivot_data_field(fm_workbook_t* wb, std::size_t sheet_index,
                                                     std::size_t pivot_index, const fm_pivot_data_field_t* spec,
                                                     std::size_t* out_index) {
  clear_last_error();
  if (auto rc = check_pivot_pointers(wb, {spec, out_index}); rc != 0) {
    return rc;
  }
  formulon::pivot::PivotTable* table = nullptr;
  formulon::pivot::PivotDataField df;
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = prepare_data_field(wb, sheet_index, pivot_index, *spec, std::nullopt, &table, &df); rc != 0) {
    return rc;
  }
  if (fm_status_t gate = formulon::c_api::parts::begin_counted_edit(wb, formulon::EditSettle::kWhenCounting);
      gate != 0) {
    return gate;
  }
  const fm_status_t applied = apply_add_pivot_data_field(wb, sheet_index, pivot_index, *spec, std::move(df), out_index);
  return formulon::c_api::parts::finish_counted_edit(wb, applied, formulon::EditPasses{1, false});
}

extern "C" fm_status_t fm_sheet_clear_pivot_data_fields(fm_workbook_t* wb, std::size_t sheet_index,
                                                        std::size_t pivot_index) {
  clear_last_error();
  formulon::pivot::PivotTable* table = nullptr;
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (fm_status_t rc = resolve_pivot_checked(wb, sheet_index, pivot_index, &table); rc != 0) {
    return rc;
  }
  if (fm_status_t gate = formulon::c_api::parts::begin_counted_edit(wb, formulon::EditSettle::kWhenCounting);
      gate != 0) {
    return gate;
  }
  const fm_status_t applied = apply_clear_pivot_data_fields(wb, sheet_index, pivot_index);
  return formulon::c_api::parts::finish_counted_edit(wb, applied, formulon::EditPasses{1, false});
}

extern "C" fm_status_t fm_sheet_set_pivot_data_field(fm_workbook_t* wb, std::size_t sheet_index,
                                                     std::size_t pivot_index, std::size_t data_field_index,
                                                     const fm_pivot_data_field_t* spec) {
  clear_last_error();
  if (auto rc = check_pivot_pointers(wb, {spec}); rc != 0) {
    return rc;
  }
  formulon::pivot::PivotTable* table = nullptr;
  formulon::pivot::PivotDataField df;
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = prepare_data_field(wb, sheet_index, pivot_index, *spec, data_field_index, &table, &df); rc != 0) {
    return rc;
  }
  if (fm_status_t gate = formulon::c_api::parts::begin_counted_edit(wb, formulon::EditSettle::kWhenCounting);
      gate != 0) {
    return gate;
  }
  const fm_status_t applied =
      apply_set_pivot_data_field(wb, sheet_index, pivot_index, data_field_index, *spec, std::move(df));
  return formulon::c_api::parts::finish_counted_edit(wb, applied, formulon::EditPasses{1, false});
}

extern "C" fm_status_t fm_sheet_get_pivot_data_field_at(const fm_workbook_t* wb, std::size_t sheet_index,
                                                        std::size_t pivot_index, std::size_t data_field_index,
                                                        fm_pivot_data_field_t* out) {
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
  if (auto rc = check_index(data_field_index, table->data_fields().size(), "data_field_index"); rc != 0) {
    return rc;
  }
  if (auto rc = begin_record(out); rc != 0) {
    return rc;
  }
  const formulon::pivot::PivotDataField& df = table->data_fields()[data_field_index];
  out->name = df.name.c_str();
  out->field_index = df.field_index;
  out->aggregation = static_cast<fm_pivot_aggregation_t>(df.aggregation);
  out->number_format = text_or_null(pivot_num_fmt_code(wb->workbook(), df.number_format));
  out->show_as = static_cast<fm_pivot_show_values_as_t>(df.show_as);
  out->has_show_as_base_field = df.show_as_base_field.has_value() ? 1 : 0;
  out->show_as_base_field = df.show_as_base_field.value_or(0U);
  out->has_show_as_base_item = df.show_as_base_item.has_value() ? 1 : 0;
  out->show_as_base_item = df.show_as_base_item.value_or(0U);
  return 0;
}

extern "C" fm_status_t fm_sheet_get_pivot_data_field_default_name(const fm_workbook_t* wb, std::size_t sheet_index,
                                                                  std::size_t pivot_index, std::size_t field_index,
                                                                  std::int32_t aggregation,
                                                                  std::size_t exclude_data_field, const char** out) {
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
  if (auto rc = check_enum_domain(aggregation, 0, FM_PIVOT_AGGREGATION_VARP, "aggregation"); rc != 0) {
    return rc;
  }
  if (auto rc = check_index(field_index, table->fields().size(), "field_index"); rc != 0) {
    return rc;
  }
  std::optional<std::size_t> exclude;
  if (exclude_data_field != FM_PIVOT_DATA_FIELD_NONE) {
    if (auto rc = check_index(exclude_data_field, table->data_fields().size(), "exclude_data_field"); rc != 0) {
      return rc;
    }
    exclude = exclude_data_field;
  }
  const formulon::pivot::Aggregation agg = pivot_agg_from_fm(static_cast<fm_pivot_aggregation_t>(aggregation));
  const formulon::ExcelProfile profile = wb->workbook().excel_profile();
  const formulon::pivot::PivotCache* cache = find_cache(wb->workbook(), table->pivot_cache_id());
  *out = publish_scratch(wb, default_data_field_name(*table, cache, agg, field_index, profile, exclude));
  return 0;
}
