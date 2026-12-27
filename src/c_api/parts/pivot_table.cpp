//
// C ABI - PivotTable mutation surface (tables, field order). Fields, filters,
// data fields and table settings live in `pivot_field.cpp` / `pivot_filter.cpp` /
// `pivot_data_field.cpp` / `pivot_options.cpp`; shared helpers come from `pivot_internal.h`.

#include "pivot/pivot_table.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <memory>
#include <optional>
#include <string>
#include <utility>
#include <vector>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "c_api/parts/pivot_internal.h"
#include "c_api/parts/struct_v1_sizes.h"
#include "c_api/parts/table_style_defaults.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_index.h"
#include "pivot/pivot_locale.h"
#include "sheet.h"
#include "sheet_name.h"
#include "utils/error.h"
#include "utils/status_macros.h"
#include "workbook.h"

using formulon::c_api::parts::check_cell_coord;
using formulon::c_api::parts::check_index;
using formulon::c_api::parts::check_record_size;
using formulon::c_api::parts::check_sheet;
using formulon::c_api::parts::check_sheet_cell;
using formulon::c_api::parts::check_utf8;
using formulon::c_api::parts::check_wb_pointers;
using formulon::c_api::parts::clear_last_error;
using formulon::c_api::parts::ensure_calculated;
using formulon::c_api::parts::finish_status;
using formulon::c_api::parts::invalid_argument;
using formulon::c_api::parts::new_pivot_style;
using formulon::c_api::parts::not_found;
using formulon::c_api::parts::null_argument;
using formulon::c_api::parts::pivot_spill_info;
using formulon::c_api::parts::PivotEdit;
using formulon::c_api::parts::project_pivot;
using formulon::c_api::parts::reset_record;
using formulon::c_api::parts::resolve_cache;
using formulon::c_api::parts::resolve_pivot_checked;
using formulon::c_api::parts::resolve_pivot_mut;
using formulon::c_api::parts::set_last_error;
using formulon::c_api::parts::set_values_position;
using formulon::c_api::parts::SheetUse;

namespace {

fm_status_t apply_rename_pivot(fm_workbook_t* wb, std::size_t sheet_index, std::size_t pivot_index,
                               const char* utf8_name) {
  formulon::pivot::PivotTable* table = nullptr;
  if (fm_status_t rc = resolve_pivot_mut(wb, sheet_index, pivot_index, &table); rc != 0) {
    return rc;
  }
  PivotEdit edit(wb->workbook(), sheet_index, pivot_index, *table);
  RETURN_IF_ERROR_WITH(wb->workbook().rename_pivot(sheet_index, pivot_index, utf8_name), set_last_error);
  return edit.commit();
}

fm_status_t apply_project_pivot(fm_workbook_t* wb, std::size_t sheet_index, std::size_t pivot_index) {
  return finish_status(project_pivot(wb->workbook(), sheet_index, pivot_index, formulon::ReportPlacement::kBlock));
}

fm_status_t apply_add_pivot(fm_workbook_t* wb, std::size_t sheet_index, const fm_pivot_spec_t& spec,
                            std::size_t* out_pivot_index) {
  auto table = std::make_unique<formulon::pivot::PivotTable>();
  table->set_name(spec.name);
  table->set_pivot_cache_id(spec.cache_id);
  // Default span is 1x1; callers can adjust it with `fm_sheet_set_pivot_anchor`.
  table->set_anchor(spec.anchor_row, spec.anchor_col, 1U, 1U);
  // Preserve the creating profile's Values caption across locales.
  table->set_data_caption(
      formulon::pivot::pivot_layout_options_for(wb->workbook().excel_profile(), wb->workbook().text_index_unit())
          .values_label);
  table->set_style_info(new_pivot_style(wb->workbook()));
  table->apply_new_pivot_defaults();
  // The model rejects a taken or empty name and creates one field per cache field.
  ASSIGN_OR_RETURN_WITH(auto added, wb->workbook().add_pivot(sheet_index, std::move(table)), set_last_error);
  formulon::Sheet& sheet = wb->workbook().sheet(sheet_index);
  const std::size_t pivot_index = added;
  // A report that cannot be placed is not created.
  if (auto projected = project_pivot(wb->workbook(), sheet_index, pivot_index, formulon::ReportPlacement::kRefuse);
      !projected) {
    auto& pivots = sheet.mutable_pivot_tables();
    pivots.erase(pivots.begin() + static_cast<std::ptrdiff_t>(pivot_index));
    return set_last_error(projected.error());
  }
  // A pivot is removed when the workbook's default style excludes PivotTables.
  if (auto rc = formulon::c_api::parts::check_default_style_kind(wb->workbook(), formulon::StyleKind::kPivot);
      rc != 0) {
    RETURN_IF_ERROR_WITH(wb->workbook().clear_pivot_projection(sheet_index, pivot_index), set_last_error);
    auto& pivots = sheet.mutable_pivot_tables();
    pivots.erase(pivots.begin() + static_cast<std::ptrdiff_t>(pivot_index));
    return rc;
  }
  *out_pivot_index = pivot_index;
  wb->workbook().mark_pivot_data_readers_dirty();
  return 0;
}

fm_status_t apply_remove_pivot(fm_workbook_t* wb, std::size_t sheet_index, std::size_t pivot_index) {
  RETURN_IF_ERROR_WITH(wb->workbook().remove_pivot(sheet_index, pivot_index), set_last_error);
  wb->workbook().mark_pivot_data_readers_dirty();
  return 0;
}

fm_status_t apply_set_pivot_anchor(fm_workbook_t* wb, std::size_t sheet_index, std::size_t pivot_index,
                                   std::uint32_t anchor_row, std::uint32_t anchor_col) {
  return finish_status(wb->workbook().move_pivot(sheet_index, pivot_index, anchor_row, anchor_col));
}

fm_status_t apply_show_pivot_details(fm_workbook_t* wb, std::size_t sheet_index, std::size_t pivot_index,
                                     std::uint32_t row, std::uint32_t col, std::size_t* out_sheet_index) {
  ASSIGN_OR_RETURN_WITH(auto created, wb->workbook().show_pivot_details(sheet_index, pivot_index, row, col),
                        set_last_error);
  *out_sheet_index = created;
  return 0;
}

}  // namespace

// ---------------------------------------------------------------------------
// PivotTable lifecycle / metadata
// ---------------------------------------------------------------------------

extern "C" fm_status_t fm_sheet_add_pivot(fm_workbook_t* wb, std::size_t sheet_index, const fm_pivot_spec_t* spec,
                                          std::size_t* out_pivot_index) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {spec, out_pivot_index}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*spec); rc != 0) {
    return rc;
  }
  if (spec->name == nullptr) {
    return null_argument("name");
  }
  if (auto rc = check_utf8({spec->name}); rc != 0) {
    return rc;
  }
  const formulon::pivot::PivotCache* cache = nullptr;
  if (auto rc = resolve_cache(wb, spec->cache_id, &cache); rc != 0) {
    return rc;
  }
  if (auto rc = check_cell_coord(spec->anchor_row, spec->anchor_col); rc != 0) {
    return rc;
  }
  const formulon::Sheet& sheet = wb->workbook().sheet(sheet_index);
  if (auto rc = finish_status(formulon::Workbook::check_pivot_name(sheet, spec->name, sheet.pivot_tables().size()));
      rc != 0) {
    return rc;
  }
  if (fm_status_t gate = formulon::c_api::parts::begin_counted_edit(wb, formulon::EditSettle::kWhenCounting);
      gate != 0) {
    return gate;
  }
  const fm_status_t applied = apply_add_pivot(wb, sheet_index, *spec, out_pivot_index);
  return formulon::c_api::parts::finish_counted_edit(wb, applied, formulon::EditPasses{1, true});
}

extern "C" fm_status_t fm_sheet_remove_pivot(fm_workbook_t* wb, std::size_t sheet_index, std::size_t pivot_index) {
  clear_last_error();
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  const formulon::Sheet& sheet = wb->workbook().sheet(sheet_index);
  const auto& pivots = sheet.pivot_tables();
  if (auto rc = check_index(pivot_index, pivots.size(), "pivot_index"); rc != 0) {
    return rc;
  }
  if (auto rc = finish_status(wb->workbook().check_pivot_slot(sheet_index, pivot_index)); rc != 0) {
    return rc;
  }
  if (fm_status_t gate = formulon::c_api::parts::begin_counted_edit(wb, formulon::EditSettle::kWhenCounting);
      gate != 0) {
    return gate;
  }
  const fm_status_t applied = apply_remove_pivot(wb, sheet_index, pivot_index);
  return formulon::c_api::parts::finish_counted_edit(wb, applied, formulon::EditPasses{1, true});
}

extern "C" fm_status_t fm_sheet_rename_pivot(fm_workbook_t* wb, std::size_t sheet_index, std::size_t pivot_index,
                                             const char* utf8_name) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {utf8_name}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_utf8({utf8_name}); rc != 0) {
    return rc;
  }
  formulon::pivot::PivotTable* table = nullptr;
  if (fm_status_t rc = resolve_pivot_checked(wb, sheet_index, pivot_index, &table); rc != 0) {
    return rc;
  }
  if (auto rc = formulon::c_api::parts::finish_status(
          formulon::Workbook::check_pivot_name(wb->workbook().sheet(sheet_index), utf8_name, pivot_index));
      rc != 0) {
    return rc;
  }
  if (fm_status_t gate = formulon::c_api::parts::begin_counted_edit(wb, formulon::EditSettle::kWhenCounting);
      gate != 0) {
    return gate;
  }
  const fm_status_t applied = apply_rename_pivot(wb, sheet_index, pivot_index, utf8_name);
  return formulon::c_api::parts::finish_counted_edit(wb, applied, formulon::EditPasses{1, false});
}

extern "C" fm_status_t fm_sheet_set_pivot_anchor(fm_workbook_t* wb, std::size_t sheet_index, std::size_t pivot_index,
                                                 std::uint32_t anchor_row, std::uint32_t anchor_col) {
  clear_last_error();
  // Reject before `set_anchor` so downstream layout never starts outside the grid.
  if (auto rc = check_sheet_cell(wb, sheet_index, SheetUse::kWorksheet, anchor_row, anchor_col); rc != 0) {
    return rc;
  }
  formulon::pivot::PivotTable* table = nullptr;
  if (fm_status_t rc = resolve_pivot_checked(wb, sheet_index, pivot_index, &table); rc != 0) {
    return rc;
  }
  if (fm_status_t gate = formulon::c_api::parts::begin_counted_edit(wb, formulon::EditSettle::kWhenCounting);
      gate != 0) {
    return gate;
  }
  const fm_status_t applied = apply_set_pivot_anchor(wb, sheet_index, pivot_index, anchor_row, anchor_col);
  return formulon::c_api::parts::finish_counted_edit(wb, applied, formulon::EditPasses{1, true});
}

extern "C" fm_status_t fm_sheet_show_pivot_details(fm_workbook_t* wb, std::size_t sheet_index, std::size_t pivot_index,
                                                   std::uint32_t row, std::uint32_t col, std::size_t* out_sheet_index) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_sheet_index}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_index(pivot_index, wb->workbook().sheet(sheet_index).pivot_tables().size(), "pivot_index");
      rc != 0) {
    return rc;
  }
  if (auto rc = check_cell_coord(row, col); rc != 0) {
    return rc;
  }
  if (auto rc = finish_status(wb->workbook().check_show_pivot_details(sheet_index, pivot_index)); rc != 0) {
    return rc;
  }
  if (fm_status_t gate = formulon::c_api::parts::begin_counted_edit(wb, formulon::EditSettle::kWhenCounting);
      gate != 0) {
    return gate;
  }
  const fm_status_t applied = apply_show_pivot_details(wb, sheet_index, pivot_index, row, col, out_sheet_index);
  return formulon::c_api::parts::finish_counted_edit(wb, applied, formulon::EditPasses{1, true});
}

// PivotTable field order (row / col)
// ---------------------------------------------------------------------------

namespace {

// The axis the Values level sits on, as the layout resolves it: the rows when
// they record a position, else the columns. Meaningful only with two or more
// data fields; fewer leave no Values level at all.
bool values_on_rows(const formulon::pivot::PivotTable& table) {
  return table.row_values_position().has_value();
}

bool has_values_level(const formulon::pivot::PivotTable& table) {
  return table.data_fields().size() >= 2U;
}

// Common backing for `set_row_field_order` / `set_col_field_order`.
struct FieldOrderRequest {
  std::vector<std::uint8_t> requested_field;
  std::vector<std::uint32_t> requested_order;
  std::optional<std::size_t> values_slot;
};

fm_status_t validate_field_order(const formulon::pivot::PivotTable& table, const std::uint32_t* indices,
                                 std::size_t count, bool row, FieldOrderRequest* request) {
  const std::size_t field_count = table.fields().size();
  constexpr std::uint8_t kNotRequested = 0U;
  constexpr std::uint8_t kRequested = 1U;
  request->requested_field.assign(field_count, kNotRequested);
  // The getter exposes the axis vector's storage, so copy the request before
  // updating either order in case `indices` aliases one of them. The Values
  // level is split off: `values_slot` is its index among the fields.
  request->requested_order.clear();
  request->values_slot.reset();
  for (std::size_t i = 0; i < count; ++i) {
    if (indices[i] == FM_PIVOT_VALUES_FIELD) {
      if (request->values_slot.has_value()) {
        return invalid_argument("indices must not list the Values field twice", "i=" + std::to_string(i));
      }
      request->values_slot = request->requested_order.size();
      continue;
    }
    if (auto rc = check_index(indices[i], field_count, "indices[i]"); rc != 0) {
      return rc;
    }
    if (request->requested_field[indices[i]] != kNotRequested) {
      return invalid_argument("indices must not list a field twice",
                              "i=" + std::to_string(i) + " value=" + std::to_string(indices[i]));
    }
    request->requested_field[indices[i]] = kRequested;
    request->requested_order.push_back(indices[i]);
  }
  const bool holds_values = has_values_level(table) && values_on_rows(table) == row;
  if (request->values_slot.has_value() && !has_values_level(table)) {
    return invalid_argument("indices lists the Values field, which needs at least two data fields",
                            "data_fields=" + std::to_string(table.data_fields().size()));
  }
  if (holds_values && !request->values_slot.has_value()) {
    return invalid_argument("indices must list the Values field that is on this axis");
  }
  return 0;
}

fm_status_t apply_field_order(fm_workbook_t* wb, std::size_t sheet_index, std::size_t pivot_index,
                              const FieldOrderRequest& request, bool row) {
  formulon::pivot::PivotTable* table = nullptr;
  if (fm_status_t rc = resolve_pivot_mut(wb, sheet_index, pivot_index, &table); rc != 0) {
    return rc;
  }
  constexpr std::uint8_t kNotRequested = 0U;
  constexpr std::uint8_t kRequested = 1U;
  constexpr std::uint8_t kAlreadyRemoved = 2U;
  std::vector<std::uint8_t> requested_field = request.requested_field;
  const std::vector<std::uint32_t>& requested_order = request.requested_order;
  const std::optional<std::size_t> values_slot = request.values_slot;
  const std::size_t field_count = table->fields().size();
  // The list is the axis's whole membership: a field left out comes off the
  // axis, and a listed field moves onto it from wherever it was.
  PivotEdit edit(wb->workbook(), sheet_index, pivot_index, *table);
  const formulon::pivot::PivotAxis axis = row ? formulon::pivot::PivotAxis::Row : formulon::pivot::PivotAxis::Col;
  std::vector<std::uint32_t>& target = row ? table->mutable_row_field_order() : table->mutable_col_field_order();
  for (const std::uint32_t field : target) {
    if (field < field_count && requested_field[field] == kNotRequested) {
      table->set_field_axis(field, formulon::pivot::PivotAxis::None);
    }
  }
  for (const std::uint32_t field : requested_order) {
    table->set_field_axis(field, axis);
  }

  // Remove each requested field's first occurrence from the opposite order,
  // preserving its stable order even if a loaded document contains duplicates.
  std::vector<std::uint32_t>& opposite = row ? table->mutable_col_field_order() : table->mutable_row_field_order();
  const std::optional<std::size_t> opposite_values_position =
      row ? table->col_values_position() : table->row_values_position();
  std::size_t removed_before_values = 0U;
  std::size_t kept = 0U;
  for (std::size_t read = 0U; read < opposite.size(); ++read) {
    const std::uint32_t field = opposite[read];
    if (field < field_count && requested_field[field] == kRequested) {
      requested_field[field] = kAlreadyRemoved;
      if (opposite_values_position.has_value() && read < *opposite_values_position) {
        ++removed_before_values;
      }
      continue;
    }
    if (kept != read) {
      opposite[kept] = field;
    }
    ++kept;
  }
  opposite.resize(kept);
  if (opposite_values_position.has_value() && removed_before_values > 0U) {
    set_values_position(*table, !row, *opposite_values_position - removed_before_values);
  }
  target.assign(requested_order.begin(), requested_order.end());
  if (values_slot.has_value()) {
    // The Values level moves here; the other axis gives it up.
    set_values_position(*table, row, *values_slot);
    set_values_position(*table, !row, std::nullopt);
  } else {
    // Keep a Values marker within the new order's slots.
    const std::optional<std::size_t> values_position =
        row ? table->row_values_position() : table->col_values_position();
    if (values_position.has_value() && *values_position > requested_order.size()) {
      set_values_position(*table, row, requested_order.size());
    }
  }
  return edit.commit();
}

}  // namespace

extern "C" fm_status_t fm_sheet_set_pivot_row_field_order(fm_workbook_t* wb, std::size_t sheet_index,
                                                          std::size_t pivot_index, const std::uint32_t* indices,
                                                          std::size_t count) {
  clear_last_error();
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (count > 0 && indices == nullptr) {
    return null_argument("indices");
  }
  formulon::pivot::PivotTable* table = nullptr;
  if (auto rc = resolve_pivot_mut(wb, sheet_index, pivot_index, &table); rc != 0) {
    return rc;
  }
  FieldOrderRequest request;
  if (auto rc = validate_field_order(*table, indices, count, true, &request); rc != 0) {
    return rc;
  }
  if (fm_status_t gate = formulon::c_api::parts::begin_counted_edit(wb, formulon::EditSettle::kWhenCounting);
      gate != 0) {
    return gate;
  }
  const fm_status_t applied = apply_field_order(wb, sheet_index, pivot_index, request, true);
  return formulon::c_api::parts::finish_counted_edit(wb, applied, formulon::EditPasses{1, false});
}

extern "C" fm_status_t fm_sheet_set_pivot_column_field_order(fm_workbook_t* wb, std::size_t sheet_index,
                                                             std::size_t pivot_index, const std::uint32_t* indices,
                                                             std::size_t count) {
  clear_last_error();
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheet); rc != 0) {
    return rc;
  }
  if (count > 0 && indices == nullptr) {
    return null_argument("indices");
  }
  formulon::pivot::PivotTable* table = nullptr;
  if (auto rc = resolve_pivot_mut(wb, sheet_index, pivot_index, &table); rc != 0) {
    return rc;
  }
  FieldOrderRequest request;
  if (auto rc = validate_field_order(*table, indices, count, false, &request); rc != 0) {
    return rc;
  }
  if (fm_status_t gate = formulon::c_api::parts::begin_counted_edit(wb, formulon::EditSettle::kWhenCounting);
      gate != 0) {
    return gate;
  }
  const fm_status_t applied = apply_field_order(wb, sheet_index, pivot_index, request, false);
  return formulon::c_api::parts::finish_counted_edit(wb, applied, formulon::EditPasses{1, false});
}

// ---------------------------------------------------------------------------
// PivotTable definition read-back
// ---------------------------------------------------------------------------

namespace {

fm_status_t get_field_order(const fm_workbook_t* wb, std::size_t sheet_index, std::size_t pivot_index,
                            std::uint32_t* out, std::size_t capacity, std::size_t* out_count, bool row) {
  if (out == nullptr && capacity > 0U) {
    return null_argument("out");
  }
  const formulon::pivot::PivotTable* table = nullptr;
  if (auto rc = resolve_pivot_checked(wb, {out_count}, sheet_index, pivot_index, &table); rc != 0) {
    return rc;
  }
  const std::vector<std::uint32_t>& order = row ? table->row_field_order() : table->col_field_order();
  // The Values level is listed on the axis that holds it; the columns hold it,
  // at the end, when the table records no position.
  std::optional<std::size_t> values_slot;
  if (has_values_level(*table) && values_on_rows(*table) == row) {
    values_slot = row ? table->row_values_position() : table->col_values_position().value_or(order.size());
  }
  std::vector<std::uint32_t> listing(order.begin(), order.end());
  if (values_slot.has_value()) {
    const std::size_t slot = std::min(*values_slot, order.size());
    listing.insert(listing.begin() + static_cast<std::ptrdiff_t>(slot), FM_PIVOT_VALUES_FIELD);
  }
  std::copy_n(listing.begin(), std::min(capacity, listing.size()), out);
  *out_count = listing.size();
  return 0;
}

}  // namespace

extern "C" fm_status_t fm_sheet_get_pivot_cache_id(const fm_workbook_t* wb, std::size_t sheet_index,
                                                   std::size_t pivot_index, std::uint32_t* out_cache_id) {
  clear_last_error();
  const formulon::pivot::PivotTable* table = nullptr;
  if (auto rc = check_wb_pointers(wb, {out_cache_id}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  if (auto rc = resolve_pivot_checked(wb, {out_cache_id}, sheet_index, pivot_index, &table); rc != 0) {
    return rc;
  }
  *out_cache_id = table->pivot_cache_id();
  return 0;
}

extern "C" fm_status_t fm_sheet_get_pivot_name(const fm_workbook_t* wb, std::size_t sheet_index,
                                               std::size_t pivot_index, const char** out_name) {
  clear_last_error();
  const formulon::pivot::PivotTable* table = nullptr;
  if (auto rc = check_wb_pointers(wb, {out_name}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  if (auto rc = resolve_pivot_checked(wb, {out_name}, sheet_index, pivot_index, &table); rc != 0) {
    return rc;
  }
  *out_name = table->name().c_str();
  return 0;
}

extern "C" fm_status_t fm_sheet_get_pivot_index(const fm_workbook_t* wb, std::size_t sheet_index, const char* name,
                                                std::int32_t* out_present, std::size_t* out_pivot_index) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_present, out_pivot_index}); rc != 0) {
    return rc;
  }
  *out_present = 0;
  *out_pivot_index = 0;
  if (name == nullptr) {
    return null_argument("name");
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  if (auto rc = check_utf8({name}); rc != 0) {
    return rc;
  }
  const auto& pivots = wb->workbook().sheet(sheet_index).pivot_tables();
  const std::size_t found =
      formulon::sheet_names::resolve_by(pivots.size(), [&](std::size_t at, formulon::sheet_names::Fold fold) {
        return pivots[at] != nullptr && formulon::sheet_names::same(pivots[at]->name(), name, fold);
      });
  if (found != formulon::sheet_names::kNotFound) {
    *out_present = 1;
    *out_pivot_index = found;
  }
  return 0;
}

extern "C" fm_status_t fm_sheet_get_pivot_runtime_id(const fm_workbook_t* wb, std::size_t sheet_index,
                                                     std::size_t pivot_index, std::uint32_t* out) {
  clear_last_error();
  const formulon::pivot::PivotTable* table = nullptr;
  if (auto rc = check_wb_pointers(wb, {out}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  if (auto rc = resolve_pivot_checked(wb, {out}, sheet_index, pivot_index, &table); rc != 0) {
    return rc;
  }
  formulon::RuntimeId& id = table->runtime_id();
  if (id.value() == 0U) {
    id.assign(wb->workbook().allocate_runtime_id());
  }
  *out = id.value();
  return 0;
}

extern "C" fm_status_t fm_sheet_resolve_pivot_runtime_id(const fm_workbook_t* wb, std::size_t sheet_index,
                                                         std::uint32_t id, std::size_t* out_pivot_index) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_pivot_index}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  const auto& pivots = wb->workbook().sheet(sheet_index).pivot_tables();
  // Zero is the id of a pivot nobody has asked about, so it names none.
  for (std::size_t i = 0; id != 0U && i < pivots.size(); ++i) {
    if (pivots[i] != nullptr && pivots[i]->runtime_id().value() == id) {
      *out_pivot_index = i;
      return 0;
    }
  }
  return not_found(("id " + std::to_string(id) + " names no pivot on the sheet").c_str(),
                   "sheet_index=" + std::to_string(sheet_index) + " id=" + std::to_string(id));
}

extern "C" fm_status_t fm_sheet_get_pivot_row_field_order(const fm_workbook_t* wb, std::size_t sheet_index,
                                                          std::size_t pivot_index, std::uint32_t* out,
                                                          std::size_t capacity, std::size_t* out_count) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_count}); rc != 0) {
    return rc;
  }
  if (out == nullptr && capacity > 0U) {
    return null_argument();
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  return get_field_order(wb, sheet_index, pivot_index, out, capacity, out_count, true);
}

extern "C" fm_status_t fm_sheet_get_pivot_column_field_order(const fm_workbook_t* wb, std::size_t sheet_index,
                                                             std::size_t pivot_index, std::uint32_t* out,
                                                             std::size_t capacity, std::size_t* out_count) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_count}); rc != 0) {
    return rc;
  }
  if (out == nullptr && capacity > 0U) {
    return null_argument();
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  return get_field_order(wb, sheet_index, pivot_index, out, capacity, out_count, false);
}

// ---------------------------------------------------------------------------
// PivotTable projection
// ---------------------------------------------------------------------------

extern "C" fm_status_t fm_sheet_project_pivot(fm_workbook_t* wb, std::size_t sheet_index, std::size_t pivot_index) {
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
  const fm_status_t applied = apply_project_pivot(wb, sheet_index, pivot_index);
  return formulon::c_api::parts::finish_counted_edit(wb, applied, formulon::EditPasses{1, false});
}

extern "C" fm_status_t fm_sheet_is_pivot_projection_pending(const fm_workbook_t* wb, std::size_t sheet_index,
                                                            std::size_t pivot_index, std::int32_t* out) {
  clear_last_error();
  const formulon::pivot::PivotTable* table = nullptr;
  if (auto rc = check_wb_pointers(wb, {out}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  if (auto rc = resolve_pivot_checked(wb, {out}, sheet_index, pivot_index, &table); rc != 0) {
    return rc;
  }
  *out = table->projection_pending() ? 1 : 0;
  return 0;
}

extern "C" fm_status_t fm_sheet_get_pivot_spill(const fm_workbook_t* wb, std::size_t sheet_index,
                                                std::size_t pivot_index, std::int32_t* out_present,
                                                fm_spill_info_t* out) {
  clear_last_error();
  const formulon::pivot::PivotTable* table = nullptr;
  if (auto rc = check_wb_pointers(wb, {out_present, out}); rc != 0) {
    return rc;
  }
  if (auto rc = check_sheet(wb, sheet_index, SheetUse::kWorksheetOrChartsheet); rc != 0) {
    return rc;
  }
  if (auto rc = resolve_pivot_checked(wb, {out_present, out}, sheet_index, pivot_index, &table); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*out); rc != 0) {
    return rc;
  }
  // A recalc renders a blocked report whose range came free.
  if (auto rc = ensure_calculated(wb); rc != 0) {
    return rc;
  }
  reset_record(out);
  out->cause = FM_SPILL_CAUSE_ABSENT;
  *out_present = 0;
  if (pivot_spill_info(*table, out)) {
    *out_present = 1;
  }
  return 0;
}
