//
// C ABI - PivotCache shared items: the per-field shared-item read-back, the
// typed `add_shared_item_*` entries and the clear entry. Shared helpers come
// from `pivot_internal.h`.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <vector>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "c_api/parts/pivot_internal.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_refresh.h"
#include "pivot/shared_items_hints.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

using formulon::c_api::parts::begin_counted_edit;
using formulon::c_api::parts::check_date_serial;
using formulon::c_api::parts::check_finite;
using formulon::c_api::parts::check_flag;
using formulon::c_api::parts::check_index;
using formulon::c_api::parts::check_utf8;
using formulon::c_api::parts::check_wb_pointers;
using formulon::c_api::parts::clear_last_error;
using formulon::c_api::parts::finish_counted_edit;
using formulon::c_api::parts::fresh_read_scratch;
using formulon::c_api::parts::intern_cache_text;
using formulon::c_api::parts::invalid_error_code;
using formulon::c_api::parts::invalidate_pivot_results_for_cache;
using formulon::c_api::parts::is_valid_error_code;
using formulon::c_api::parts::lookup_cache_field;
using formulon::c_api::parts::null_argument;
using formulon::c_api::parts::resolve_cache_mut;
using formulon::c_api::parts::set_binding_error;
using formulon::c_api::parts::value_to_fm;

extern "C" fm_status_t fm_workbook_get_pivot_cache_field_shared_item_count(const fm_workbook_t* wb,
                                                                           std::uint32_t cache_id,
                                                                           std::size_t field_index,
                                                                           std::size_t* out_count) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_count}); rc != 0) {
    return rc;
  }
  fm_status_t status = 0;
  const auto* field = lookup_cache_field(wb, cache_id, field_index, &status);
  if (field == nullptr) {
    return status;
  }
  *out_count = field->shared_items.size();
  return 0;
}

extern "C" fm_status_t fm_workbook_get_pivot_cache_field_shared_item_value(const fm_workbook_t* wb,
                                                                           std::uint32_t cache_id,
                                                                           std::size_t field_index,
                                                                           std::size_t item_index, fm_value_t* out) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out}); rc != 0) {
    return rc;
  }
  fm_status_t status = 0;
  const auto* field = lookup_cache_field(wb, cache_id, field_index, &status);
  if (field == nullptr) {
    return status;
  }
  if (fm_status_t rc = check_index(item_index, field->shared_items.size(), "item_index"); rc != 0) {
    return rc;
  }
  value_to_fm(field->shared_items[item_index], fresh_read_scratch(wb), out);
  return 0;
}

extern "C" fm_status_t fm_workbook_is_pivot_cache_field_shared_item_date(const fm_workbook_t* wb,
                                                                         std::uint32_t cache_id,
                                                                         std::size_t field_index,
                                                                         std::size_t item_index,
                                                                         std::int32_t* out_is_date) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {out_is_date}); rc != 0) {
    return rc;
  }
  fm_status_t status = 0;
  const auto* field = lookup_cache_field(wb, cache_id, field_index, &status);
  if (field == nullptr) {
    return status;
  }
  if (fm_status_t rc = check_index(item_index, field->shared_items.size(), "item_index"); rc != 0) {
    return rc;
  }
  *out_is_date = item_index < field->shared_item_is_date.size() && field->shared_item_is_date[item_index] ? 1 : 0;
  return 0;
}

namespace {

// Common front-half for the four `add_shared_item_*` entry points: NULL
// guard, lookup, and field-bounds check. Returns the cache field on
// success, or NULL after writing the binding error and reporting the
// matching status through `out_status`, so the caller returns the same
// code `fm_last_error_code` records.
formulon::pivot::PivotCacheField* lookup_cache_field_mut(fm_workbook_t* wb, std::uint32_t cache_id,
                                                         std::size_t field_index, fm_status_t* out_status,
                                                         formulon::pivot::PivotCache** out_cache = nullptr) {
  formulon::pivot::PivotCache* cache = nullptr;
  if (*out_status = resolve_cache_mut(wb, cache_id, &cache); *out_status != 0) {
    return nullptr;
  }
  if (*out_status = check_index(field_index, cache->fields().size(), "field_index"); *out_status != 0) {
    return nullptr;
  }
  // The shared-item mutators all resolve their field through here, so
  // invalidate dependent layout caches once at the shared choke point.
  invalidate_pivot_results_for_cache(wb->workbook(), cache_id);
  if (out_cache != nullptr) {
    *out_cache = cache;
  }
  formulon::pivot::PivotCacheField& field = cache->mutable_fields()[field_index];
  formulon::pivot::forget_stated_hints(field);
  return &field;
}

class UnheldItem;
fm_status_t refuse_held_item(const fm_workbook_t* wb, std::uint32_t cache_id, std::size_t field_index,
                             const formulon::Value& value, bool is_date, std::optional<UnheldItem>* out_unheld);

// An item the entry point's `refuse_held_item` found the field not to hold; only that check makes one, and the add
// steps take it instead of searching again (the settle between them does not change shared items).
class UnheldItem {
 public:
  const formulon::Value& value() const { return value_; }

 private:
  explicit UnheldItem(const formulon::Value& value) : value_(value) {}
  friend fm_status_t refuse_held_item(const fm_workbook_t* wb, std::uint32_t cache_id, std::size_t field_index,
                                      const formulon::Value& value, bool is_date,
                                      std::optional<UnheldItem>* out_unheld);

  formulon::Value value_;
};

// Refuses a shared item cache field `field_index` already holds under the
// item fold (case only; a date and a number of one serial are two items).
fm_status_t refuse_held_item(const fm_workbook_t* wb, std::uint32_t cache_id, std::size_t field_index,
                             const formulon::Value& value, bool is_date, std::optional<UnheldItem>* out_unheld) {
  if (wb == nullptr) {
    return null_argument("wb");
  }
  fm_status_t status = 0;
  const auto* field = lookup_cache_field(wb, cache_id, field_index, &status);
  if (field == nullptr) {
    return status;
  }
  // A linear scan, so authoring N items one call at a time is quadratic: accepted, as a cache that large comes from a
  // load or a refresh, which index the items by hash.
  if (const std::optional<std::uint32_t> held = formulon::pivot::find_shared_item(*field, value, is_date)) {
    return set_binding_error(formulon::FormulonErrorCode::kAlreadyExists, "the field already holds this shared item",
                             "field_index=" + std::to_string(field_index) + " item_index=" + std::to_string(*held));
  }
  out_unheld->emplace(UnheldItem(value));
  return 0;
}

// Shared tail of the non-date, non-text `add_shared_item_*` entry points:
// appends the unheld item and reports its index.
fm_status_t append_shared_item(fm_workbook_t* wb, std::uint32_t cache_id, std::size_t field_index,
                               const UnheldItem& item, std::size_t* out_shared_item_index) {
  fm_status_t status = 0;
  auto* field = lookup_cache_field_mut(wb, cache_id, field_index, &status);
  if (field == nullptr) {
    return status;
  }
  field->shared_items.push_back(item.value());
  *out_shared_item_index = field->shared_items.size() - 1U;
  return 0;
}

fm_status_t apply_add_shared_item_date(fm_workbook_t* wb, std::uint32_t cache_id, std::size_t field_index,
                                       const UnheldItem& item, std::size_t* out_shared_item_index) {
  fm_status_t status = 0;
  auto* field = lookup_cache_field_mut(wb, cache_id, field_index, &status);
  if (field == nullptr) {
    return status;
  }
  field->shared_item_is_date.resize(field->shared_items.size(), false);
  field->shared_items.push_back(item.value());
  field->shared_item_is_date.push_back(true);
  *out_shared_item_index = field->shared_items.size() - 1U;
  return 0;
}

fm_status_t apply_add_shared_item_text(fm_workbook_t* wb, std::uint32_t cache_id, std::size_t field_index,
                                       const UnheldItem& item, std::size_t* out_shared_item_index) {
  formulon::pivot::PivotCache* cache = nullptr;
  fm_status_t status = 0;
  auto* field = lookup_cache_field_mut(wb, cache_id, field_index, &status, &cache);
  if (field == nullptr) {
    return status;
  }
  field->shared_items.push_back(intern_cache_text(*cache, item.value().as_text()));
  *out_shared_item_index = field->shared_items.size() - 1U;
  return 0;
}

fm_status_t apply_clear_shared_items(fm_workbook_t* wb, std::uint32_t cache_id, std::size_t field_index) {
  formulon::pivot::PivotCache* cache = nullptr;
  fm_status_t status = 0;
  auto* field = lookup_cache_field_mut(wb, cache_id, field_index, &status, &cache);
  if (field == nullptr) {
    return status;
  }
  std::vector<formulon::pivot::PivotCalculatedItem>& entries = cache->mutable_calculated_items();
  entries.erase(std::remove_if(entries.begin(), entries.end(),
                               [field_index](const formulon::pivot::PivotCalculatedItem& entry) {
                                 return entry.cache_field_index == field_index;
                               }),
                entries.end());
  // A formula of another field's item for some of these items keeps the field and no items, as after a refresh that
  // leaves the field without shared items.
  for (formulon::pivot::PivotCalculatedItem& entry : entries) {
    for (formulon::pivot::PivotAreaReference& reference : entry.area.references) {
      if (reference.field == field_index) {
        reference.items.clear();
      }
    }
  }
  field->shared_items.clear();
  field->shared_item_is_date.clear();
  field->shared_item_is_calculated.clear();
  field->shared_item_is_missing.clear();
  field->shared_item_picture.clear();
  field->items_follow_values = false;
  // The calculated item that held them is gone.
  formulon::pivot::forget_stated_hints(*field);
  return 0;
}

}  // namespace

extern "C" fm_status_t fm_workbook_add_pivot_cache_field_shared_item_number(fm_workbook_t* wb, std::uint32_t cache_id,
                                                                            std::size_t field_index, double value,
                                                                            std::size_t* out_shared_item_index) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (out_shared_item_index == nullptr) {
    return null_argument("out_shared_item_index");
  }
  if (const fm_status_t st = check_finite(value, "value")) {
    return st;
  }
  std::optional<UnheldItem> unheld;
  if (fm_status_t rc = refuse_held_item(wb, cache_id, field_index, formulon::Value::number(value), false, &unheld);
      rc != 0) {
    return rc;
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied = append_shared_item(wb, cache_id, field_index, *unheld, out_shared_item_index);
  return finish_counted_edit(wb, applied, {1U, true});
}

extern "C" fm_status_t fm_workbook_add_pivot_cache_field_shared_item_date(fm_workbook_t* wb, std::uint32_t cache_id,
                                                                          std::size_t field_index, double serial,
                                                                          std::size_t* out_shared_item_index) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (out_shared_item_index == nullptr) {
    return null_argument("out_shared_item_index");
  }
  if (const fm_status_t st = check_finite(serial, "serial")) {
    return st;
  }
  if (const fm_status_t st = check_date_serial(wb, serial)) {
    return st;
  }
  std::optional<UnheldItem> unheld;
  if (fm_status_t rc = refuse_held_item(wb, cache_id, field_index, formulon::Value::number(serial), true, &unheld);
      rc != 0) {
    return rc;
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied = apply_add_shared_item_date(wb, cache_id, field_index, *unheld, out_shared_item_index);
  return finish_counted_edit(wb, applied, {1U, true});
}

extern "C" fm_status_t fm_workbook_add_pivot_cache_field_shared_item_text(fm_workbook_t* wb, std::uint32_t cache_id,
                                                                          std::size_t field_index, const char* utf8,
                                                                          std::size_t* out_shared_item_index) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (out_shared_item_index == nullptr) {
    return null_argument("out_shared_item_index");
  }
  if (utf8 == nullptr) {
    return null_argument("text");
  }
  if (auto rc = check_utf8({utf8}); rc != 0) {
    return rc;
  }
  std::optional<UnheldItem> unheld;
  if (fm_status_t rc =
          refuse_held_item(wb, cache_id, field_index, formulon::Value::text(std::string_view(utf8)), false, &unheld);
      rc != 0) {
    return rc;
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied = apply_add_shared_item_text(wb, cache_id, field_index, *unheld, out_shared_item_index);
  return finish_counted_edit(wb, applied, {1U, true});
}

extern "C" fm_status_t fm_workbook_add_pivot_cache_field_shared_item_bool(fm_workbook_t* wb, std::uint32_t cache_id,
                                                                          std::size_t field_index, std::int32_t value,
                                                                          std::size_t* out_shared_item_index) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (out_shared_item_index == nullptr) {
    return null_argument("out_shared_item_index");
  }
  if (auto rc = check_flag(value, "value"); rc != 0) {
    return rc;
  }
  std::optional<UnheldItem> unheld;
  if (fm_status_t rc =
          refuse_held_item(wb, cache_id, field_index, formulon::Value::boolean(value != 0), false, &unheld);
      rc != 0) {
    return rc;
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied = append_shared_item(wb, cache_id, field_index, *unheld, out_shared_item_index);
  return finish_counted_edit(wb, applied, {1U, true});
}

extern "C" fm_status_t fm_workbook_add_pivot_cache_field_shared_item_blank(fm_workbook_t* wb, std::uint32_t cache_id,
                                                                           std::size_t field_index,
                                                                           std::size_t* out_shared_item_index) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (out_shared_item_index == nullptr) {
    return null_argument("out_shared_item_index");
  }
  std::optional<UnheldItem> unheld;
  if (fm_status_t rc = refuse_held_item(wb, cache_id, field_index, formulon::Value::blank(), false, &unheld); rc != 0) {
    return rc;
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied = append_shared_item(wb, cache_id, field_index, *unheld, out_shared_item_index);
  return finish_counted_edit(wb, applied, {1U, true});
}

extern "C" fm_status_t fm_workbook_add_pivot_cache_field_shared_item_error(fm_workbook_t* wb, std::uint32_t cache_id,
                                                                           std::size_t field_index, int32_t error,
                                                                           std::size_t* out_shared_item_index) {
  clear_last_error();
  if (auto rc = check_wb_pointers(wb, {}); rc != 0) {
    return rc;
  }
  if (out_shared_item_index == nullptr) {
    return null_argument("out_shared_item_index");
  }
  if (!is_valid_error_code(error)) {
    return invalid_error_code(error, "error");
  }
  const formulon::Value error_value = formulon::Value::error(static_cast<formulon::ErrorCode>(error));
  std::optional<UnheldItem> unheld;
  if (fm_status_t rc = refuse_held_item(wb, cache_id, field_index, error_value, false, &unheld); rc != 0) {
    return rc;
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied = append_shared_item(wb, cache_id, field_index, *unheld, out_shared_item_index);
  return finish_counted_edit(wb, applied, {1U, true});
}

extern "C" fm_status_t fm_workbook_clear_pivot_cache_field_shared_items(fm_workbook_t* wb, std::uint32_t cache_id,
                                                                        std::size_t field_index) {
  clear_last_error();
  if (wb == nullptr) {
    return null_argument("wb");
  }
  fm_status_t status = 0;
  if (lookup_cache_field(wb, cache_id, field_index, &status) == nullptr) {
    return status;
  }
  if (const fm_status_t gate = begin_counted_edit(wb, formulon::EditSettle::kWhenCounting); gate != 0) {
    return gate;
  }
  const fm_status_t applied = apply_clear_shared_items(wb, cache_id, field_index);
  return finish_counted_edit(wb, applied, {1U, true});
}
