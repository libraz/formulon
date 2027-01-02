//
// C ABI - PivotCache mutation surface (caches, fields, records). Shared items
// live in `pivot_shared_items.cpp`, calculated fields and items in
// `pivot_calculated.cpp`, the PivotTable mutation surface in `pivot_table.cpp`;
// they share helpers from `pivot_internal.h`.

#include "pivot/pivot_cache.h"

#include <algorithm>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <limits>
#include <memory>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "c_api/parts/pivot_internal.h"
#include "c_api/parts/struct_v1_sizes.h"
#include "drawing/slicer_edit.h"
#include "eval/a1_parse.h"
#include "eval/function_registry.h"
#include "pivot/field_remap.h"
#include "pivot/pivot_refresh.h"
#include "pivot/pivot_source.h"
#include "pivot/record_access.h"
#include "pivot/shared_items_hints.h"
#include "sheet.h"
#include "sheet_name.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "value.h"
#include "workbook.h"

using formulon::c_api::parts::begin_counted_edit;
using formulon::c_api::parts::begin_record;
using formulon::c_api::parts::c_str_or_null;
using formulon::c_api::parts::cache_not_found;
using formulon::c_api::parts::cache_tables;
using formulon::c_api::parts::check_date_serial;
using formulon::c_api::parts::check_finite;
using formulon::c_api::parts::check_flag;
using formulon::c_api::parts::check_index;
using formulon::c_api::parts::check_patch_op;
using formulon::c_api::parts::check_record_size;
using formulon::c_api::parts::check_utf8;
using formulon::c_api::parts::check_wb_pointers;
using formulon::c_api::parts::clear_last_error;
using formulon::c_api::parts::context_number;
using formulon::c_api::parts::display_formula_text;
using formulon::c_api::parts::empty_field;
using formulon::c_api::parts::find_cache;
using formulon::c_api::parts::finish_counted_edit;
using formulon::c_api::parts::finish_status;
using formulon::c_api::parts::finish_xml_edit;
using formulon::c_api::parts::fresh_read_scratch;
using formulon::c_api::parts::grow_record_cells;
using formulon::c_api::parts::invalid_argument;
using formulon::c_api::parts::invalid_argument_at;
using formulon::c_api::parts::invalid_error_code;
using formulon::c_api::parts::invalidate_pivot_results_for_cache;
using formulon::c_api::parts::is_valid_error_code;
using formulon::c_api::parts::lookup_cache_field;
using formulon::c_api::parts::mark_cache_pivots_pending;
using formulon::c_api::parts::null_argument;
using formulon::c_api::parts::precondition_failed;
using formulon::c_api::parts::publish_scratch;
using formulon::c_api::parts::resolve_cache;
using formulon::c_api::parts::resolve_cache_mut;
using formulon::c_api::parts::set_binding_error;
using formulon::c_api::parts::set_last_error;
using formulon::c_api::parts::text_or_empty;
using formulon::c_api::parts::to_cell_rect;
using formulon::c_api::parts::value_to_fm;
using formulon::c_api::parts::with_formula_prefix;

namespace {

// Forgets the hints every field was read with, once the record list changed.
void forget_all_hints(formulon::pivot::PivotCache& cache) {
  for (formulon::pivot::PivotCacheField& field : cache.mutable_fields()) {
    formulon::pivot::forget_stated_hints(field);
  }
}

// The flag `has` marks as written, else the schema default `fallback`.
std::int32_t effective_flag(bool has, bool value, bool fallback) {
  return (has ? value : fallback) ? 1 : 0;
}

// The `<sharedItems>` hints of cache field `field_index` as the file spells
// them, else the hints derived from the values it holds: its shared items, or
// the record column when it has none.
formulon::pivot::SharedItemsHints field_hints(const formulon::pivot::PivotCache& cache, std::size_t field_index,
                                              bool date1904) {
  const formulon::pivot::PivotCacheField& field = cache.fields()[field_index];
  if (field.shared_items_hints.present) {
    return field.shared_items_hints;
  }
  if (!field.shared_items.empty()) {
    return formulon::pivot::derive_shared_items_hints(field.shared_items, field.shared_item_is_date, date1904);
  }
  std::vector<formulon::Value> values;
  std::vector<bool> is_date;
  values.reserve(cache.records().size());
  is_date.reserve(cache.records().size());
  for (const formulon::pivot::PivotCacheRecord& record : cache.records()) {
    values.push_back(formulon::pivot::cell_value(cache, record, field_index));
    is_date.push_back(field_index < record.cell_is_date.size() && record.cell_is_date[field_index]);
  }
  return formulon::pivot::derive_shared_items_hints(values, is_date, date1904);
}

fm_status_t apply_set_pivot_cache_worksheet_source(fm_workbook_t* wb, std::uint32_t cache_id,
                                                   const fm_pivot_worksheet_source_t* source) {
  formulon::pivot::PivotCache* cache = nullptr;
  if (fm_status_t rc = resolve_cache_mut(wb, cache_id, &cache); rc != 0) {
    return rc;
  }
  formulon::pivot::WorksheetSource& src = cache->mutable_worksheet_source();
  if (source == nullptr) {
    src = formulon::pivot::WorksheetSource{};
    invalidate_pivot_results_for_cache(wb->workbook(), cache_id);
    return 0;
  }
  cache->mutable_cache_source_attrs().clear();
  cache->mutable_cache_source_children_xml().clear();
  src.present = true;
  src.ref = text_or_empty(source->ref);
  src.sheet = text_or_empty(source->sheet);
  src.name = text_or_empty(source->name);
  invalidate_pivot_results_for_cache(wb->workbook(), cache_id);
  return 0;
}

}  // namespace

// ---------------------------------------------------------------------------
// PivotCache lifecycle / enumeration
// ---------------------------------------------------------------------------

extern "C" fm_status_t fm_workbook_get_pivot_cache_count(const fm_workbook_t* wb, std::size_t* out_count) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_count}); rc != 0) {
    return rc;
  }
  *out_count = wb->workbook().pivot_caches().size();
  return 0;
}

extern "C" fm_status_t fm_workbook_get_pivot_cache_id_at(const fm_workbook_t* wb, std::size_t idx,
                                                         std::uint32_t* out_cache_id) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_cache_id}); rc != 0) {
    return rc;
  }
  const auto& caches = wb->workbook().pivot_caches();
  if (auto rc = check_index(idx, caches.size(), "index"); rc != 0) {
    return rc;
  }
  *out_cache_id = caches[idx]->cache_id();
  return 0;
}

extern "C" fm_status_t fm_workbook_add_pivot_cache(fm_workbook_t* wb, std::uint32_t requested_id,
                                                   std::uint32_t* out_cache_id) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_cache_id}); rc != 0) {
    return rc;
  }
  std::uint32_t assigned = requested_id;
  const std::vector<std::uint32_t> kept_ids = wb->workbook().kept_pivot_cache_ids();
  // Without memory the list may lack an id in use.
  if (auto rc = finish_xml_edit(); rc != 0) {
    return rc;
  }
  if (requested_id == 0U) {
    std::uint32_t max_id = kept_ids.empty() ? 0U : *std::max_element(kept_ids.begin(), kept_ids.end());
    bool any = !kept_ids.empty();
    for (const auto& c : wb->workbook().pivot_caches()) {
      if (c == nullptr) {
        continue;
      }
      any = true;
      if (c->cache_id() > max_id) {
        max_id = c->cache_id();
      }
    }
    if (any && max_id == std::numeric_limits<std::uint32_t>::max()) {
      return invalid_argument("requested_id must be given because no cache id is left to assign",
                              "max_existing_id=" + std::to_string(max_id));
    }
    assigned = any ? (max_id + 1U) : 1U;
  } else {
    if (find_cache(wb->workbook(), requested_id) != nullptr ||
        std::find(kept_ids.begin(), kept_ids.end(), requested_id) != kept_ids.end()) {
      return set_binding_error(formulon::FormulonErrorCode::kAlreadyExists, "requested_id already in use",
                               "requested_id=" + std::to_string(requested_id));
    }
  }
  auto cache = std::make_unique<formulon::pivot::PivotCache>();
  cache->set_cache_id(assigned);
  wb->workbook().add_pivot_cache(std::move(cache));
  *out_cache_id = assigned;
  return 0;
}

extern "C" fm_status_t fm_workbook_remove_pivot_cache(fm_workbook_t* wb, std::uint32_t cache_id) {
  clear_last_error();
  if (wb == nullptr) {
    return null_argument("wb");
  }
  formulon::Workbook& book = wb->workbook();
  // Reject removal when any pivot still references the cache.
  for (std::size_t s = 0; s < book.sheet_count(); ++s) {
    const formulon::Sheet& sheet = book.sheet(s);
    for (const auto& pt : sheet.pivot_tables()) {
      if (pt != nullptr && pt->pivot_cache_id() == cache_id) {
        return precondition_failed("cache still referenced by a pivot table",
                                   "cache_id=" + std::to_string(cache_id) + " sheet_index=" + std::to_string(s));
      }
    }
  }
  if (find_cache(book, cache_id) == nullptr) {
    return cache_not_found(cache_id);
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  auto& caches = book.mutable_pivot_caches();
  const auto it = std::find_if(caches.begin(), caches.end(), [cache_id](const auto& cache) {
    return cache != nullptr && cache->cache_id() == cache_id;
  });
  if (it == caches.end()) {
    return finish_counted_edit(wb, cache_not_found(cache_id), {1U, true});
  }
  formulon::remove_pivot_cache_slicers(book, **it);
  caches.erase(it);
  return finish_counted_edit(wb, 0, {1U, true});
}

extern "C" fm_status_t fm_workbook_get_pivot_cache_worksheet_source(const fm_workbook_t* wb, std::uint32_t cache_id,
                                                                    std::int32_t* out_present,
                                                                    fm_pivot_worksheet_source_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_present, out}); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*out); rc != 0) {
    return rc;
  }
  const formulon::pivot::PivotCache* cache = nullptr;
  if (fm_status_t rc = resolve_cache(wb, cache_id, &cache); rc != 0) {
    return rc;
  }
  const formulon::pivot::WorksheetSource& src = cache->worksheet_source();
  fm_pivot_worksheet_source_t result{};
  result.struct_size = out->struct_size;
  if (src.present) {
    result.ref = c_str_or_null(src.ref);
    result.sheet = c_str_or_null(src.sheet);
    result.name = c_str_or_null(src.name);
  }
  *out_present = src.present ? 1 : 0;
  *out = result;
  return 0;
}

extern "C" fm_status_t fm_workbook_get_pivot_cache_worksheet_source_range(const fm_workbook_t* wb,
                                                                          std::uint32_t cache_id,
                                                                          std::int32_t* out_present,
                                                                          fm_sheet_rect_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_present, out}); rc != 0) {
    return rc;
  }
  const formulon::pivot::PivotCache* cache = nullptr;
  if (fm_status_t rc = resolve_cache(wb, cache_id, &cache); rc != 0) {
    return rc;
  }
  const auto resolved = formulon::pivot::resolve_worksheet_source(wb->workbook(), *cache);
  if (!resolved) {
    if (resolved.error().code != formulon::FormulonErrorCode::kPreconditionFailed) {
      return set_last_error(resolved.error());
    }
    *out_present = 0;
    *out = fm_sheet_rect_t{};
    return 0;
  }
  *out = fm_sheet_rect_t{static_cast<std::uint32_t>(resolved.value().sheet), to_cell_rect(resolved.value().rect)};
  *out_present = 1;
  return 0;
}

extern "C" fm_status_t fm_workbook_set_pivot_cache_worksheet_source(fm_workbook_t* wb, std::uint32_t cache_id,
                                                                    const fm_pivot_worksheet_source_t* source) {
  clear_last_error();
  if (wb == nullptr) {
    return null_argument("wb");
  }
  const formulon::pivot::PivotCache* cache = nullptr;
  if (fm_status_t rc = resolve_cache(wb, cache_id, &cache); rc != 0) {
    return rc;
  }
  if (source != nullptr) {
    if (auto rc = check_record_size(*source); rc != 0) {
      return rc;
    }
    if (auto rc = check_utf8({source->ref, source->sheet, source->name}); rc != 0) {
      return rc;
    }
    const struct {
      const char* text;
      const char* field;
    } attributes[] = {{source->ref, "source.ref"}, {source->sheet, "source.sheet"}, {source->name, "source.name"}};
    for (const auto& attribute : attributes) {
      if (attribute.text != nullptr && attribute.text[0] == '\0') {
        return empty_field(attribute.field);
      }
    }
    // Excel refuses to open a worksheet source whose ref carries the sheet.
    if (source->ref != nullptr && !formulon::eval::refs_internal::parse_a1_ref(source->ref).sheet.empty()) {
      return invalid_argument("source.ref must not name a sheet; give the sheet in source.sheet");
    }
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied = apply_set_pivot_cache_worksheet_source(wb, cache_id, source);
  return finish_counted_edit(wb, applied, {1U, true});
}

extern "C" fm_status_t fm_workbook_refresh_pivot_cache(fm_workbook_t* wb, std::uint32_t cache_id) {
  clear_last_error();
  formulon::pivot::PivotCache* cache = nullptr;
  if (fm_status_t rc = resolve_cache_mut(wb, cache_id, &cache); rc != 0) {
    return rc;
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied =
      finish_status(wb->workbook().refresh_pivot_cache(cache_id, formulon::eval::default_registry()));
  return finish_counted_edit(wb, applied, {1U, false});
}

// ---------------------------------------------------------------------------
// PivotCache fields
// ---------------------------------------------------------------------------

extern "C" fm_status_t fm_workbook_get_pivot_cache_field_count(const fm_workbook_t* wb, std::uint32_t cache_id,
                                                               std::size_t* out_count) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_count}); rc != 0) {
    return rc;
  }
  const formulon::pivot::PivotCache* cache = nullptr;
  if (fm_status_t rc = resolve_cache(wb, cache_id, &cache); rc != 0) {
    return rc;
  }
  *out_count = cache->fields().size();
  return 0;
}

extern "C" fm_status_t fm_workbook_get_pivot_cache_field_name(const fm_workbook_t* wb, std::uint32_t cache_id,
                                                              std::size_t field_index, const char** out_utf8) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_utf8}); rc != 0) {
    return rc;
  }
  fm_status_t status = 0;
  const auto* field = lookup_cache_field(wb, cache_id, field_index, &status);
  if (field == nullptr) {
    return status;
  }
  *out_utf8 = field->name.c_str();
  return 0;
}

extern "C" fm_status_t fm_workbook_get_pivot_cache_field_index(const fm_workbook_t* wb, std::uint32_t cache_id,
                                                               const char* name, std::int32_t* out_present,
                                                               std::size_t* out_field_index) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_present, out_field_index}); rc != 0) {
    return rc;
  }
  *out_present = 0;
  *out_field_index = 0;
  if (name == nullptr) {
    return null_argument("name");
  }
  const formulon::pivot::PivotCache* cache = nullptr;
  if (fm_status_t rc = resolve_cache(wb, cache_id, &cache); rc != 0) {
    return rc;
  }
  if (auto rc = check_utf8({name}); rc != 0) {
    return rc;
  }
  const std::size_t found = formulon::sheet_names::resolve_named(cache->fields(), name);
  if (found != formulon::sheet_names::kNotFound) {
    *out_present = 1;
    *out_field_index = found;
  }
  return 0;
}

extern "C" fm_status_t fm_workbook_get_pivot_cache_field_types(const fm_workbook_t* wb, std::uint32_t cache_id,
                                                               std::size_t field_index,
                                                               fm_pivot_cache_field_types_info_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out}); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*out); rc != 0) {
    return rc;
  }
  const formulon::pivot::PivotCache* cache = nullptr;
  if (fm_status_t rc = resolve_cache(wb, cache_id, &cache); rc != 0) {
    return rc;
  }
  if (auto rc = check_index(field_index, cache->fields().size(), "field_index"); rc != 0) {
    return rc;
  }
  const formulon::pivot::SharedItemsHints h = field_hints(*cache, field_index, wb->workbook().date1904());
  fm_pivot_cache_field_types_info_t result{};
  result.struct_size = out->struct_size;
  result.contains_number = effective_flag(h.has_contains_number, h.contains_number, false);
  result.contains_integer = effective_flag(h.has_contains_integer, h.contains_integer, false);
  result.contains_string = effective_flag(h.has_contains_string, h.contains_string, true);
  result.contains_blank = effective_flag(h.has_contains_blank, h.contains_blank, false);
  result.contains_date = effective_flag(h.has_contains_date, h.contains_date, false);
  result.contains_mixed_types = effective_flag(h.has_contains_mixed_types, h.contains_mixed_types, false);
  result.contains_semi_mixed_types = effective_flag(h.has_contains_semi_mixed, h.contains_semi_mixed, true);
  result.contains_non_date = effective_flag(h.has_contains_non_date, h.contains_non_date, true);
  *out = result;
  return 0;
}

extern "C" fm_status_t fm_workbook_add_pivot_cache_field(fm_workbook_t* wb, std::uint32_t cache_id,
                                                         const char* utf8_name, std::size_t* out_field_index) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {utf8_name, out_field_index}); rc != 0) {
    return rc;
  }
  if (auto rc = check_utf8({utf8_name}); rc != 0) {
    return rc;
  }
  const formulon::pivot::PivotCache* cache = nullptr;
  if (fm_status_t rc = resolve_cache(wb, cache_id, &cache); rc != 0) {
    return rc;
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  formulon::pivot::PivotCacheField field;
  field.name = utf8_name;
  // The engine appends one unplaced field to every pivot drawing from the cache.
  auto added = wb->workbook().add_pivot_cache_field(cache_id, std::move(field));
  fm_status_t applied = 0;
  if (!added) {
    applied = set_last_error(added.error());
  } else {
    *out_field_index = added.value();
    invalidate_pivot_results_for_cache(wb->workbook(), cache_id);
  }
  return finish_counted_edit(wb, applied, {1U, true});
}

extern "C" fm_status_t fm_workbook_clear_pivot_cache_fields(fm_workbook_t* wb, std::uint32_t cache_id) {
  clear_last_error();
  if (wb == nullptr) {
    return null_argument("wb");
  }
  const formulon::pivot::PivotCache* cache = nullptr;
  if (fm_status_t rc = resolve_cache(wb, cache_id, &cache); rc != 0) {
    return rc;
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  formulon::pivot::PivotCache* mutable_cache = nullptr;
  fm_status_t applied = resolve_cache_mut(wb, cache_id, &mutable_cache);
  if (applied == 0) {
    const std::vector<std::string> old_fields = formulon::pivot::cache_field_names(*mutable_cache);
    mutable_cache->mutable_fields().clear();
    mutable_cache->mutable_records().clear();
    mutable_cache->mutable_calculated_items().clear();
    // A pivot carries one field per cache field, so its own go too, with the placement, filters and formats on them.
    for (formulon::pivot::PivotTable* table : cache_tables(wb->workbook(), cache_id)) {
      formulon::pivot::remap_table(*table, *mutable_cache, formulon::pivot::FieldRemap{});
    }
    formulon::remove_lost_field_slicers(wb->workbook(), *mutable_cache, old_fields);
    invalidate_pivot_results_for_cache(wb->workbook(), cache_id);
  }
  return finish_counted_edit(wb, applied, {1U, true});
}

// ---------------------------------------------------------------------------
// PivotCache records
// ---------------------------------------------------------------------------

extern "C" fm_status_t fm_workbook_get_pivot_cache_record_count(const fm_workbook_t* wb, std::uint32_t cache_id,
                                                                std::size_t* out_count) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_count}); rc != 0) {
    return rc;
  }
  const formulon::pivot::PivotCache* cache = nullptr;
  if (fm_status_t rc = resolve_cache(wb, cache_id, &cache); rc != 0) {
    return rc;
  }
  *out_count = cache->records().size();
  return 0;
}

namespace {

// Read-only record lookup: NULL with `*out_status` set on a refusal, `out_cache` optional.
const formulon::pivot::PivotCacheRecord* lookup_record(const fm_workbook_t* wb, std::uint32_t cache_id,
                                                       std::size_t record_index, std::size_t field_index,
                                                       const formulon::pivot::PivotCache** out_cache,
                                                       fm_status_t* out_status) {
  if (wb == nullptr) {
    *out_status = null_argument("wb");
    return nullptr;
  }
  const formulon::pivot::PivotCache* cache = nullptr;
  if (*out_status = resolve_cache(wb, cache_id, &cache); *out_status != 0) {
    return nullptr;
  }
  if (*out_status = check_index(record_index, cache->records().size(), "record_index"); *out_status != 0) {
    return nullptr;
  }
  if (*out_status = check_index(field_index, cache->fields().size(), "field_index"); *out_status != 0) {
    return nullptr;
  }
  if (out_cache != nullptr) {
    *out_cache = cache;
  }
  return &cache->records()[record_index];
}

}  // namespace

extern "C" fm_status_t fm_workbook_get_pivot_cache_record_value(const fm_workbook_t* wb, std::uint32_t cache_id,
                                                                std::size_t record_index, std::size_t field_index,
                                                                fm_value_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out}); rc != 0) {
    return rc;
  }
  const formulon::pivot::PivotCache* cache = nullptr;
  fm_status_t status = 0;
  const auto* found = lookup_record(wb, cache_id, record_index, field_index, &cache, &status);
  if (found == nullptr) {
    return status;
  }
  value_to_fm(formulon::pivot::cell_value(*cache, *found, field_index), fresh_read_scratch(wb), out);
  return 0;
}

extern "C" fm_status_t fm_workbook_is_pivot_cache_record_value_date(const fm_workbook_t* wb, std::uint32_t cache_id,
                                                                    std::size_t record_index, std::size_t field_index,
                                                                    std::int32_t* out_is_date) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_is_date}); rc != 0) {
    return rc;
  }
  const formulon::pivot::PivotCache* cache = nullptr;
  fm_status_t status = 0;
  const auto* found = lookup_record(wb, cache_id, record_index, field_index, &cache, &status);
  if (found == nullptr) {
    return status;
  }
  *out_is_date = formulon::pivot::cell_is_date_value(*cache, *found, field_index) ? 1 : 0;
  return 0;
}

extern "C" fm_status_t fm_workbook_add_pivot_cache_record(fm_workbook_t* wb, std::uint32_t cache_id,
                                                          std::size_t* out_record_index) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_record_index}); rc != 0) {
    return rc;
  }
  formulon::pivot::PivotCache* cache = nullptr;
  const formulon::pivot::PivotCache* checked_cache = nullptr;
  if (fm_status_t rc = resolve_cache(wb, cache_id, &checked_cache); rc != 0) {
    return rc;
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  fm_status_t applied = resolve_cache_mut(wb, cache_id, &cache);
  if (applied == 0) {
    cache->mutable_records().emplace_back();
    forget_all_hints(*cache);
    *out_record_index = cache->records().size() - 1U;
    invalidate_pivot_results_for_cache(wb->workbook(), cache_id);
  }
  return finish_counted_edit(wb, applied, {1U, true});
}

extern "C" fm_status_t fm_workbook_clear_pivot_cache_records(fm_workbook_t* wb, std::uint32_t cache_id) {
  clear_last_error();
  if (wb == nullptr) {
    return null_argument("wb");
  }
  const formulon::pivot::PivotCache* checked_cache = nullptr;
  if (fm_status_t rc = resolve_cache(wb, cache_id, &checked_cache); rc != 0) {
    return rc;
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  formulon::pivot::PivotCache* cache = nullptr;
  fm_status_t applied = resolve_cache_mut(wb, cache_id, &cache);
  if (applied == 0) {
    cache->mutable_records().clear();
    forget_all_hints(*cache);
    invalidate_pivot_results_for_cache(wb->workbook(), cache_id);
  }
  return finish_counted_edit(wb, applied, {1U, true});
}

namespace {

// A number on a field that lists its own shared items is an item position, held in the file formats as an unsigned
// 32-bit integer. A position past the last item is one; a negative or fractional number is not.
fm_status_t check_record_position(const formulon::pivot::PivotCacheField& field, std::size_t field_index,
                                  double value) {
  if (field.shared_items.empty() || field.items_follow_values) {
    return 0;
  }
  if (value >= 0.0 && value <= static_cast<double>(std::numeric_limits<std::uint32_t>::max()) &&
      value == std::floor(value)) {
    return 0;
  }
  return invalid_argument_at("value", " must be a whole number from 0 to 4294967295 on a field that lists shared items",
                             "value=" + context_number(value) + " field_index=" + std::to_string(field_index));
}

// Resolves a record cell pointer for the `record_set_*` family. Returns
// the cell to overwrite on success, or NULL after writing the binding
// error and reporting the matching status through `out_status`, so the
// caller returns the same code `fm_last_error_code` records.
formulon::pivot::PivotCacheRecord* lookup_record_mut(fm_workbook_t* wb, std::uint32_t cache_id,
                                                     std::size_t record_index, std::size_t field_index,
                                                     formulon::pivot::PivotCache** out_cache, fm_status_t* out_status) {
  formulon::pivot::PivotCache* cache = nullptr;
  if (*out_status = resolve_cache_mut(wb, cache_id, &cache); *out_status != 0) {
    return nullptr;
  }
  if (*out_status = check_index(record_index, cache->records().size(), "record_index"); *out_status != 0) {
    return nullptr;
  }
  // A record's cell arity is bounded by the cache's declared field count (the
  // reader builds records with `cells.assign(field_count, ...)`). Reject any
  // `field_index` at or beyond that count before it reaches `grow_record_cells`,
  // where `field_index + 1` would otherwise wrap on `SIZE_MAX` and drive an
  // out-of-bounds write / runaway resize.
  if (*out_status = check_index(field_index, cache->fields().size(), "field_index"); *out_status != 0) {
    return nullptr;
  }
  formulon::pivot::PivotCacheRecord* rec = &cache->mutable_records()[record_index];
  grow_record_cells(*rec, field_index);
  formulon::pivot::forget_stated_hints(cache->mutable_fields()[field_index]);
  if (out_cache != nullptr) {
    *out_cache = cache;
  }
  return rec;
}

// Ends every record setter after its write: group fields are re-derived from
// the written base cell, and the tables drawing from the cache are marked stale.
fm_status_t finish_record_edit(fm_workbook_t* wb, std::uint32_t cache_id) {
  invalidate_pivot_results_for_cache(wb->workbook(), cache_id);
  return 0;
}

// A cell written through the C API is an inline value: it is never the index
// of a shared item (unless the field has shared items and the value is a
// number, the hand-built convention) and never a `<d>` date. Flags the record
// carries for the cell would otherwise survive the overwrite.
void reset_cell_encoding(formulon::pivot::PivotCacheRecord& rec, const formulon::pivot::PivotCacheField& field,
                         std::size_t field_index, const formulon::Value& value) {
  if (field_index < rec.cell_is_index.size()) {
    rec.cell_is_index[field_index] = !field.shared_items.empty() && value.is_number();
  }
  if (field_index < rec.cell_is_date.size()) {
    rec.cell_is_date[field_index] = false;
  }
}

// Shared body of the scalar `record_set_*` setters.
fm_status_t set_record_cell(fm_workbook_t* wb, std::uint32_t cache_id, std::size_t record_index,
                            std::size_t field_index, formulon::Value value) {
  fm_status_t status = 0;
  formulon::pivot::PivotCache* cache = nullptr;
  auto* rec = lookup_record_mut(wb, cache_id, record_index, field_index, &cache, &status);
  if (rec == nullptr) {
    return status;
  }
  if (cache->fields()[field_index].items_follow_values) {
    formulon::pivot::write_shared_record_value(*cache, record_index, field_index, value, false);
    return finish_record_edit(wb, cache_id);
  }
  reset_cell_encoding(*rec, cache->fields()[field_index], field_index, value);
  rec->cells[field_index] = std::move(value);
  return finish_record_edit(wb, cache_id);
}

fm_status_t apply_set_record_date(fm_workbook_t* wb, std::uint32_t cache_id, std::size_t record_index,
                                  std::size_t field_index, double serial) {
  fm_status_t status = 0;
  formulon::pivot::PivotCache* cache = nullptr;
  auto* rec = lookup_record_mut(wb, cache_id, record_index, field_index, &cache, &status);
  if (rec == nullptr) {
    return status;
  }
  if (cache->fields()[field_index].items_follow_values) {
    formulon::pivot::write_shared_record_value(*cache, record_index, field_index, formulon::Value::number(serial),
                                               true);
    return finish_record_edit(wb, cache_id);
  }
  rec->cells[field_index] = formulon::Value::number(serial);
  rec->cell_is_date.resize(rec->cells.size(), false);
  rec->cell_is_date[field_index] = true;
  if (field_index < rec->cell_is_index.size()) {
    rec->cell_is_index[field_index] = false;
  }
  return finish_record_edit(wb, cache_id);
}

fm_status_t apply_set_record_text(fm_workbook_t* wb, std::uint32_t cache_id, std::size_t record_index,
                                  std::size_t field_index, std::string_view text) {
  formulon::pivot::PivotCache* cache = nullptr;
  fm_status_t status = 0;
  auto* rec = lookup_record_mut(wb, cache_id, record_index, field_index, &cache, &status);
  if (rec == nullptr) {
    return status;
  }
  if (cache->fields()[field_index].items_follow_values) {
    formulon::pivot::write_shared_record_value(*cache, record_index, field_index, formulon::Value::text(text), false);
    return finish_record_edit(wb, cache_id);
  }
  // The cache reuses this coordinate's existing storage slot when present.
  FM_CHECK(cache->set_record_text(record_index, field_index, text), "record text coordinate out of range");
  reset_cell_encoding(*rec, cache->fields()[field_index], field_index, rec->cells[field_index]);
  return finish_record_edit(wb, cache_id);
}

}  // namespace

extern "C" fm_status_t fm_workbook_set_pivot_cache_record_number(fm_workbook_t* wb, std::uint32_t cache_id,
                                                                 std::size_t record_index, std::size_t field_index,
                                                                 double value) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (const fm_status_t st = check_finite(value, "value")) {
    return st;
  }
  const formulon::pivot::PivotCache* cache = nullptr;
  fm_status_t status = 0;
  if (lookup_record(wb, cache_id, record_index, field_index, &cache, &status) == nullptr) {
    return status;
  }
  if (const fm_status_t st = check_record_position(cache->fields()[field_index], field_index, value)) {
    return st;
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied = set_record_cell(wb, cache_id, record_index, field_index, formulon::Value::number(value));
  return finish_counted_edit(wb, applied, {1U, true});
}

extern "C" fm_status_t fm_workbook_set_pivot_cache_record_date(fm_workbook_t* wb, std::uint32_t cache_id,
                                                               std::size_t record_index, std::size_t field_index,
                                                               double serial) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (const fm_status_t st = check_finite(serial, "serial")) {
    return st;
  }
  if (const fm_status_t st = check_date_serial(wb, serial)) {
    return st;
  }
  fm_status_t status = 0;
  if (lookup_record(wb, cache_id, record_index, field_index, nullptr, &status) == nullptr) {
    return status;
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied = apply_set_record_date(wb, cache_id, record_index, field_index, serial);
  return finish_counted_edit(wb, applied, {1U, true});
}

extern "C" fm_status_t fm_workbook_set_pivot_cache_record_text(fm_workbook_t* wb, std::uint32_t cache_id,
                                                               std::size_t record_index, std::size_t field_index,
                                                               const char* utf8) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (utf8 == nullptr) {
    return null_argument("text");
  }
  if (auto rc = check_utf8({utf8}); rc != 0) {
    return rc;
  }
  fm_status_t status = 0;
  const formulon::pivot::PivotCacheRecord* checked =
      lookup_record(wb, cache_id, record_index, field_index, nullptr, &status);
  if (checked == nullptr) {
    return status;
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied = apply_set_record_text(wb, cache_id, record_index, field_index, std::string_view(utf8));
  return finish_counted_edit(wb, applied, {1U, true});
}

extern "C" fm_status_t fm_workbook_set_pivot_cache_record_bool(fm_workbook_t* wb, std::uint32_t cache_id,
                                                               std::size_t record_index, std::size_t field_index,
                                                               std::int32_t value) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (auto rc = check_flag(value, "value"); rc != 0) {
    return rc;
  }
  fm_status_t status = 0;
  if (lookup_record(wb, cache_id, record_index, field_index, nullptr, &status) == nullptr) {
    return status;
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied =
      set_record_cell(wb, cache_id, record_index, field_index, formulon::Value::boolean(value != 0));
  return finish_counted_edit(wb, applied, {1U, true});
}

extern "C" fm_status_t fm_workbook_set_pivot_cache_record_blank(fm_workbook_t* wb, std::uint32_t cache_id,
                                                                std::size_t record_index, std::size_t field_index) {
  clear_last_error();
  fm_status_t status = 0;
  if (lookup_record(wb, cache_id, record_index, field_index, nullptr, &status) == nullptr) {
    return status;
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied = set_record_cell(wb, cache_id, record_index, field_index, formulon::Value::blank());
  return finish_counted_edit(wb, applied, {1U, true});
}

extern "C" fm_status_t fm_workbook_set_pivot_cache_record_error(fm_workbook_t* wb, std::uint32_t cache_id,
                                                                std::size_t record_index, std::size_t field_index,
                                                                int32_t error) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (!is_valid_error_code(error)) {
    return invalid_error_code(error, "error");
  }
  fm_status_t status = 0;
  if (lookup_record(wb, cache_id, record_index, field_index, nullptr, &status) == nullptr) {
    return status;
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied = set_record_cell(wb, cache_id, record_index, field_index,
                                              formulon::Value::error(static_cast<formulon::ErrorCode>(error)));
  return finish_counted_edit(wb, applied, {1U, true});
}

// ---------------------------------------------------------------------------
// PivotCache options
// ---------------------------------------------------------------------------

namespace {

// The largest `missingItemsLimit` the API sets: one item per worksheet row.
// @limit: excel
constexpr std::int32_t kMaxMissingItemsLimit = 1048576;

}  // namespace

extern "C" fm_status_t fm_workbook_get_pivot_cache_options(const fm_workbook_t* wb, std::uint32_t cache_id,
                                                           fm_pivot_cache_options_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out}); rc != 0) {
    return rc;
  }
  const formulon::pivot::PivotCache* cache = nullptr;
  if (fm_status_t rc = resolve_cache(wb, cache_id, &cache); rc != 0) {
    return rc;
  }
  if (auto rc = begin_record(out); rc != 0) {
    return rc;
  }
  out->save_data = cache->save_data() ? 1 : 0;
  out->has_missing_items_limit = cache->missing_items_limit().has_value() ? 1 : 0;
  out->missing_items_limit = formulon::c_api::parts::saturate_int32(cache->missing_items_limit().value_or(0U));
  out->refresh_on_load = cache->refresh_on_load() ? 1 : 0;
  return 0;
}

extern "C" fm_status_t fm_workbook_update_pivot_cache_options(fm_workbook_t* wb, std::uint32_t cache_id,
                                                              const fm_pivot_cache_options_patch_t* patch) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {patch}); rc != 0) {
    return rc;
  }
  formulon::pivot::PivotCache* cache = nullptr;
  if (fm_status_t rc = resolve_cache_mut(wb, cache_id, &cache); rc != 0) {
    return rc;
  }
  if (auto rc = check_record_size(*patch); rc != 0) {
    return rc;
  }
  // The whole patch is checked before anything changes; only the limit is clearable.
  if (auto rc = check_patch_op(patch->save_data_op, "save_data", false); rc != 0) {
    return rc;
  }
  if (auto rc = check_patch_op(patch->missing_items_limit_op, "missing_items_limit", true); rc != 0) {
    return rc;
  }
  if (auto rc = check_patch_op(patch->refresh_on_load_op, "refresh_on_load", false); rc != 0) {
    return rc;
  }
  const std::optional<std::uint32_t> held = cache->missing_items_limit();
  const std::int32_t limit = patch->missing_items_limit;
  const bool limit_held = formulon::c_api::parts::is_held_setting(limit, held);
  if (patch->save_data_op == FM_PATCH_OP_SET) {
    if (auto rc = check_flag(patch->save_data, "save_data"); rc != 0) {
      return rc;
    }
  }
  if (patch->missing_items_limit_op == FM_PATCH_OP_SET) {
    if (auto rc =
            formulon::c_api::parts::check_bounded_setting(limit, 0, kMaxMissingItemsLimit, held, "missing_items_limit");
        rc != 0) {
      return rc;
    }
  }
  if (patch->refresh_on_load_op == FM_PATCH_OP_SET) {
    if (auto rc = check_flag(patch->refresh_on_load, "refresh_on_load"); rc != 0) {
      return rc;
    }
  }
  // A held limit outside the range restates the stored one and changes nothing.
  const bool limit_keeps =
      patch->missing_items_limit_op == FM_PATCH_OP_KEEP ||
      (patch->missing_items_limit_op == FM_PATCH_OP_SET && (limit < 0 || limit > kMaxMissingItemsLimit));
  if (patch->save_data_op == FM_PATCH_OP_KEEP && limit_keeps && patch->refresh_on_load_op == FM_PATCH_OP_KEEP) {
    return 0;
  }
  if (patch->save_data_op == FM_PATCH_OP_SET) {
    cache->set_save_data(patch->save_data != 0);
  }
  if (patch->missing_items_limit_op == FM_PATCH_OP_CLEAR) {
    cache->set_missing_items_limit(std::nullopt);
  } else if (patch->missing_items_limit_op == FM_PATCH_OP_SET && !limit_held) {
    cache->set_missing_items_limit(static_cast<std::uint32_t>(limit));
  }
  if (patch->refresh_on_load_op == FM_PATCH_OP_SET) {
    cache->set_refresh_on_load(patch->refresh_on_load != 0);
  }
  mark_cache_pivots_pending(wb->workbook(), cache_id);
  return 0;
}

extern "C" fm_status_t fm_workbook_get_pivot_cache_field_formula(const fm_workbook_t* wb, std::uint32_t cache_id,
                                                                 std::size_t field_index, std::int32_t* out_present,
                                                                 const char** out_formula) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_present, out_formula}); rc != 0) {
    return rc;
  }
  fm_status_t status = 0;
  const auto* field = lookup_cache_field(wb, cache_id, field_index, &status);
  if (field == nullptr) {
    return status;
  }
  if (!field->formula.has_value() || field->formula->empty()) {
    *out_present = 0;
    *out_formula = nullptr;
  } else {
    *out_present = 1;
    *out_formula = publish_scratch(wb, with_formula_prefix(display_formula_text(wb->workbook(), *field->formula, {})));
  }
  return 0;
}
