//
// Implementation of the workbook-level pivot lookups and item-label
// resolution. See pivot_index.h for the public contract.

#include "pivot/pivot_index.h"

#include <cstddef>
#include <cstdint>
#include <memory>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "pivot/field_grouping.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_table.h"
#include "pivot/pivot_types.h"
#include "pivot/record_access.h"
#include "pivot/value_order.h"
#include "sheet.h"
#include "sheet_name.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace pivot {

bool pivot_name_taken(const Sheet& sheet, std::string_view name, std::size_t self) noexcept {
  const auto& pivots = sheet.pivot_tables();
  for (std::size_t i = 0; i < pivots.size(); ++i) {
    if (i != self && pivots[i] != nullptr && sheet_names::write_collides(pivots[i]->name(), name)) {
      return true;
    }
  }
  return false;
}

const PivotTable* find_pivot_at_anchor(const Workbook& wb, std::string_view sheet_name, std::uint32_t row,
                                       std::uint32_t col) noexcept {
  // Resolve the sheet via the workbook's Unicode-simple-fold lookup so this
  // helper agrees with `EvalContext::resolve_ref` on sheet identity.
  const Sheet* sheet = wb.sheet_by_name(sheet_name);
  if (sheet == nullptr) {
    return nullptr;
  }
  for (const std::unique_ptr<PivotTable>& pt : sheet->pivot_tables()) {
    if (pt == nullptr) {
      continue;
    }
    if (pt->contains(row, col)) {
      return pt.get();
    }
  }
  return nullptr;
}

const Value* pivot_item_cache_value(const PivotCache& cache, std::size_t field_index, const PivotItem& item) {
  if (field_index >= cache.fields().size()) {
    return nullptr;
  }
  const PivotCacheField& field = cache.fields()[field_index];
  // A grouped field's items index its `<groupItems>`, not its shared items.
  const std::vector<Value>& items = has_group_items(field) ? field.field_group->group_items : field.shared_items;
  if (item.cache_index >= items.size()) {
    return nullptr;
  }
  return &items[item.cache_index];
}

std::optional<Value> pivot_item_record_value(const PivotCache& cache, std::size_t field_index, const PivotItem& item) {
  if (!item.has_cache_index) {
    return std::nullopt;
  }
  const Value* bound = pivot_item_cache_value(cache, field_index, item);
  if (bound == nullptr) {
    return std::nullopt;
  }
  if (has_group_items(cache.fields()[field_index])) {
    return Value::number(static_cast<double>(item.cache_index));
  }
  return *bound;
}

std::optional<ItemIdentity> pivot_item_identity(const PivotCache& cache, std::size_t field_index,
                                                const PivotItem& item) {
  std::optional<Value> value = pivot_item_record_value(cache, field_index, item);
  if (!value.has_value()) {
    return std::nullopt;
  }
  const PivotCacheField& field = cache.fields()[field_index];
  const bool is_date =
      value->is_number() && !has_group_items(field) && flag_at(field.shared_item_is_date, item.cache_index);
  return ItemIdentity{std::move(*value), is_date};
}

ItemIdentity shared_item_identity(const PivotCache& cache, std::size_t field_index, std::size_t k) {
  const PivotCacheField& field = cache.fields()[field_index];
  const Value& value = field.shared_items[k];
  return ItemIdentity{value, value.is_number() && flag_at(field.shared_item_is_date, k)};
}

ItemIdentity axis_cell_identity(const PivotCache& cache, const PivotCacheRecord& record, std::size_t field_index,
                                bool date1904) {
  Value value = axis_cell_value(cache, record, field_index, date1904);
  const bool is_date = value.is_number() && field_index < cache.fields().size() &&
                       !has_group_items(cache.fields()[field_index]) && cell_is_date_value(cache, record, field_index);
  return ItemIdentity{std::move(value), is_date};
}

std::string pivot_item_label(const PivotCache& cache, std::size_t field_index, const PivotItem& item) {
  if (!item.name.empty()) {
    return item.name;
  }
  const Value* bound = pivot_item_cache_value(cache, field_index, item);
  return bound != nullptr ? display_string(*bound) : std::string();
}

void resolve_pivot_names(PivotTable& table, const PivotCache& cache) {
  const std::vector<PivotCacheField>& cache_fields = cache.fields();
  std::vector<PivotField>& fields = table.mutable_fields();
  for (std::size_t fi = 0; fi < fields.size(); ++fi) {
    if (fi >= cache_fields.size()) {
      break;
    }
    PivotField& field = fields[fi];
    if (field.source_name.empty()) {
      field.source_name = cache_fields[fi].name;
    }
    for (PivotItem& item : field.items) {
      if (item.name.empty()) {
        item.name = pivot_item_label(cache, fi, item);
      }
    }
  }
  // A filter decoded from `<filters>` names its field by index; the public
  // shape names it, and the name is known only now.
  for (PivotFilter& filter : table.mutable_active_filters()) {
    if (filter.field_name.empty() && filter.source.has_value() && filter.source->field_index < fields.size()) {
      filter.field_name = fields[filter.source->field_index].source_name;
    }
  }
}

void resolve_all_pivot_names(Workbook& wb) {
  for (std::unique_ptr<PivotCache>& cache : wb.mutable_pivot_caches()) {
    if (cache != nullptr) {
      materialize_group_fields(*cache, wb.date1904());
    }
  }
  for (std::size_t si = 0; si < wb.sheet_count(); ++si) {
    for (std::unique_ptr<PivotTable>& pt : wb.sheet(si).mutable_pivot_tables()) {
      if (pt == nullptr) {
        continue;
      }
      if (const PivotCache* cache = wb.find_pivot_cache(pt->pivot_cache_id()); cache != nullptr) {
        resolve_pivot_names(*pt, *cache);
      }
    }
  }
}

}  // namespace pivot
}  // namespace formulon
