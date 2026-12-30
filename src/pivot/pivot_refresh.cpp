// @size-budget: 9 KB
//
// Pivot cache rebuild from source values. See the header for the rules.

#include "pivot/pivot_refresh.h"

#include <algorithm>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <cstring>
#include <initializer_list>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_map>
#include <unordered_set>
#include <utility>
#include <vector>

#include "excel_profile.h"
#include "pivot/calculated_internal.h"
#include "pivot/date_serial.h"
#include "pivot/field_grouping.h"
#include "pivot/field_grouping_internal.h"
#include "pivot/field_remap.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_locale.h"
#include "pivot/pivot_types.h"
#include "pivot/record_access.h"
#include "pivot/shared_items_hints.h"
#include "pivot/value_order.h"
#include "sheet_name.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/index_sort.h"
#include "utils/status_macros.h"
#include "value.h"

namespace formulon::pivot {
namespace {

bool any_set(const std::vector<bool>& flags) {
  return std::find(flags.begin(), flags.end(), true) != flags.end();
}

// Hash key of a field name under the header fold.
std::string header_key(std::string_view name) {
  if (std::optional<std::string> key = sheet_names::wide_key(name)) {
    return "w" + *key;
  }
  return "b" + std::string(name);
}

}  // namespace

namespace detail {

namespace {

// The bits a number keys on: -0 joins 0, a NaN keeps its own bits.
std::uint64_t number_key_bits(double v) {
  const double d = v == 0.0 ? 0.0 : v;
  std::uint64_t bits = 0;
  std::memcpy(&bits, &d, sizeof d);
  return bits;
}

// Whether a kind keys as the shared "m" key of `item_key`.
bool keys_as_other(ValueKind kind) {
  return kind != ValueKind::Text && kind != ValueKind::Number && kind != ValueKind::Bool && kind != ValueKind::Error &&
         kind != ValueKind::Picture;
}

}  // namespace

std::size_t item_hash(const Value& v, bool is_date) {
  std::uint64_t payload = 0;
  switch (v.kind()) {
    case ValueKind::Text:
      payload = collection_names::fold_hash(v.as_text());
      break;
    case ValueKind::Number:
      payload = number_key_bits(v.as_number()) ^ (is_date ? 1U : 0U);
      break;
    case ValueKind::Bool:
      payload = v.as_boolean() ? 1U : 0U;
      break;
    case ValueKind::Error:
      payload = static_cast<std::uint64_t>(v.as_error());
      break;
    case ValueKind::Picture:
      payload = v.as_picture().picture_id;
      break;
    default:
      return 0U;
  }
  // splitmix64 finaliser over the payload and its kind.
  std::uint64_t h = payload + 0x9e3779b97f4a7c15ULL * (static_cast<std::uint64_t>(v.kind()) + 1U);
  h = (h ^ (h >> 30U)) * 0xbf58476d1ce4e5b9ULL;
  h = (h ^ (h >> 27U)) * 0x94d049bb133111ebULL;
  return static_cast<std::size_t>(h ^ (h >> 31U));
}

bool same_item_key(const Value& a, bool a_is_date, const Value& b, bool b_is_date) {
  if (a.kind() != b.kind()) {
    return keys_as_other(a.kind()) && keys_as_other(b.kind());
  }
  switch (a.kind()) {
    case ValueKind::Text:
      return collection_names::equal(a.as_text(), b.as_text());
    case ValueKind::Number:
      return a_is_date == b_is_date && number_key_bits(a.as_number()) == number_key_bits(b.as_number());
    case ValueKind::Bool:
      return a.as_boolean() == b.as_boolean();
    case ValueKind::Error:
      return a.as_error() == b.as_error();
    case ValueKind::Picture:
      return a.as_picture().picture_id == b.as_picture().picture_id;
    default:
      return true;
  }
}

}  // namespace detail

namespace {

using detail::same_item_key;

// An item's value and date flag, keyed under the item fold. Text views must outlive the map holding them.
struct ItemKey {
  Value value;
  bool is_date = false;
};

struct ItemKeyHash {
  std::size_t operator()(const ItemKey& key) const { return detail::item_hash(key.value, key.is_date); }
};

struct ItemKeyEqual {
  bool operator()(const ItemKey& a, const ItemKey& b) const {
    return same_item_key(a.value, a.is_date, b.value, b.is_date);
  }
};

template <typename T>
using ItemMap = std::unordered_map<ItemKey, T, ItemKeyHash, ItemKeyEqual>;

// `v` with any text payload copied into `cache`.
Value owned(PivotCache& cache, const Value& v) {
  return v.is_text() ? intern_text(cache.mutable_text_storage(), v.as_text()) : v;
}

void append_item(PivotCacheField& field, Value value, bool is_date, bool missing, bool calculated) {
  field.shared_items.push_back(value);
  field.shared_item_is_date.push_back(is_date);
  field.shared_item_is_missing.push_back(missing);
  field.shared_item_is_calculated.push_back(calculated);
}

// Marks shared item `index` as the source picture `picture`.
void set_item_picture(PivotCacheField& field, std::size_t index, const Value& picture) {
  field.shared_item_picture.resize(std::max(field.shared_item_picture.size(), index + 1U), Value::blank());
  field.shared_item_picture[index] = picture;
}

// Key of shared item `k` of `field`: a picture item keys on its picture, any other item on its value.
ItemKey shared_item_key(const PivotCacheField& field, std::size_t k) {
  if (k < field.shared_item_picture.size() && field.shared_item_picture[k].is_picture()) {
    return ItemKey{field.shared_item_picture[k], false};
  }
  return ItemKey{field.shared_items[k], field.shared_items[k].is_number() && flag_at(field.shared_item_is_date, k)};
}

// Gives every item in `pictures` its caption: `word`, else `word` plus the least number from
// max(2, item index) up that no text item and no earlier caption spells.
void caption_picture_items(PivotCache& cache, PivotCacheField& field, const std::vector<std::size_t>& pictures,
                           std::string_view word) {
  ItemMap<std::uint32_t> taken;
  for (std::size_t k = 0; k < field.shared_items.size(); ++k) {
    if (field.shared_items[k].is_text()) {
      taken.emplace(ItemKey{field.shared_items[k], false}, 0U);
    }
  }
  for (const std::size_t k : pictures) {
    std::string caption(word);
    if (taken.find(ItemKey{Value::text(caption), false}) != taken.end()) {
      for (std::size_t n = std::max<std::size_t>(2U, k);; ++n) {
        caption = std::string(word) + std::to_string(n);
        if (taken.find(ItemKey{Value::text(caption), false}) == taken.end()) {
          break;
        }
      }
    }
    field.shared_items[k] = intern_text(cache.mutable_text_storage(), caption);
    taken.emplace(ItemKey{field.shared_items[k], false}, 0U);
  }
}

bool is_date_range(const FieldGroup& group) {
  return group.kind == GroupKind::Range && (group.range.is_date || group.range.by != GroupBy::Range);
}

// Moves a date range group's bounds and boundary labels to the base's current dates. A years or
// multi-day group whose items differ from what creation lists for its bounds rebuilds them; `items`
// then maps each old item to the new one of the same label, and is otherwise empty: the items stay.
Expected<void, Error> refresh_date_bounds(PivotCache& cache, FieldGroup& group, const std::vector<Value>& base,
                                          const std::vector<bool>& base_is_date, const RefreshContext& context,
                                          IndexMap& items) {
  RangeGroup& range = group.range;
  // An in-place group's pivot items are its group items, so its shared-item map does not apply to them.
  items.clear();
  // Fixed bounds stay unless one is missing or unreadable, which refresh recomputes.
  const std::optional<double> stated_start =
      range.auto_start ? std::nullopt : group_date_serial(range.start_date, context.date1904);
  const std::optional<double> stated_end =
      range.auto_end ? std::nullopt : group_date_serial(range.end_date, context.date1904);
  std::optional<double> lo;
  std::optional<double> hi;
  for (std::size_t r = 0; r < base.size(); ++r) {
    if (!base[r].is_number() || !flag_at(base_is_date, r) ||
        !is_valid_date_serial(base[r].as_number(), context.date1904)) {
      continue;
    }
    const double v = base[r].as_number();
    lo = lo.has_value() ? std::min(*lo, v) : v;
    hi = hi.has_value() ? std::max(*hi, v) : v;
  }
  if (!lo.has_value() && !(stated_start.has_value() && stated_end.has_value())) {
    return Expected<void, Error>::Ok();
  }
  const GroupBounds data =
      lo.has_value() ? auto_date_group_bounds(*lo, *hi, context.date1904) : GroupBounds{*stated_start, *stated_end};
  const double start = stated_start.value_or(data.start);
  const double end = stated_end.value_or(data.end);
  if (range.by == GroupBy::Days && range.interval > 1.0) {
    RETURN_IF_ERROR(
        detail::check_group_item_count(detail::day_run_item_count(day_interval_count(range.interval), start, end),
                                       FormulonErrorCode::kPreconditionFailed));
  }
  // A stated bound keeps its saved spelling.
  const std::string start_iso = stated_start.has_value() ? range.start_date : group_date_iso(start, context.date1904);
  const std::string end_iso = stated_end.has_value() ? range.end_date : group_date_iso(end, context.date1904);
  const bool moved = start_iso != range.start_date || end_iso != range.end_date;
  range.start_date = start_iso;
  range.end_date = end_iso;
  if (range.by == GroupBy::Years || (range.by == GroupBy::Days && range.interval > 1.0)) {
    const std::vector<std::string> labels = detail::date_range_group_labels(
        range.by, day_interval_count(range.interval), start, end, context.date1904, context.profile);
    bool same = group.group_items.size() == labels.size();
    for (std::size_t n = 0; same && n < labels.size(); ++n) {
      same = group.group_items[n].is_text() && group.group_items[n].as_text() == labels[n];
    }
    if (same) {
      return Expected<void, Error>::Ok();
    }
    std::unordered_map<std::string_view, std::uint32_t> by_label;
    for (std::size_t n = 0; n < labels.size(); ++n) {
      by_label.emplace(labels[n], static_cast<std::uint32_t>(n));
    }
    items.clear();
    for (const Value& old : group.group_items) {
      const auto it = old.is_text() ? by_label.find(old.as_text()) : by_label.end();
      items.push_back(it != by_label.end() ? std::optional<std::uint32_t>(it->second) : std::nullopt);
    }
    group.group_items.clear();
    for (const std::string& label : labels) {
      group.group_items.push_back(intern_text(cache.mutable_text_storage(), label));
    }
    return Expected<void, Error>::Ok();
  }
  if (moved && group.group_items.size() >= 2U) {
    group.group_items.front() =
        intern_text(cache.mutable_text_storage(),
                    date_group_before_label(detail::group_short_date_text(start, context.date1904, context.profile)));
    group.group_items.back() =
        intern_text(cache.mutable_text_storage(),
                    date_group_after_label(detail::group_short_date_text(end, context.date1904, context.profile)));
  }
  return Expected<void, Error>::Ok();
}

// Regenerates a numeric range group's items in `profile`'s locale, an automatic
// bound first taking the base's current minimum or maximum. `items` maps each
// old group item to the new one of the same label while the two lists agree
// from the start.
Expected<void, Error> refresh_numeric_range(PivotCache& cache, FieldGroup& group, const std::vector<Value>& base,
                                            ExcelProfile profile, IndexMap& items) {
  const RangeGroup& range = group.range;
  NumericGroupState state;
  state.start = range.start_num;
  state.end = range.end_num;
  state.interval = range.interval;
  state.auto_start = range.auto_start;
  state.auto_end = range.auto_end;
  std::optional<double> lo;
  std::optional<double> hi;
  for (const Value& v : base) {
    if (v.is_number()) {
      lo = lo.has_value() ? std::min(*lo, v.as_number()) : v.as_number();
      hi = hi.has_value() ? std::max(*hi, v.as_number()) : v.as_number();
    }
  }
  const std::size_t old_count = group.group_items.size();
  items.clear();
  for (std::size_t k = 0; k < old_count; ++k) {
    items.push_back(static_cast<std::uint32_t>(k));
  }
  if (lo.has_value()) {
    state.start = state.auto_start ? *lo : state.start;
    state.end = state.auto_end ? *hi : state.end;
  }
  const std::vector<Value> old_items = group.group_items;
  RETURN_IF_ERROR(detail::set_numeric_range(cache, group, state, profile));
  std::size_t same = 0;
  while (same < old_count && same < group.group_items.size() && old_items[same] == group.group_items[same]) {
    ++same;
  }
  for (std::size_t k = same; k < old_count; ++k) {
    items[k] = std::nullopt;
  }
  return Expected<void, Error>::Ok();
}

// Gives the base items a discrete group has not seen a group item of their own.
void refresh_discrete_map(PivotCache& cache, FieldGroup& group, const PivotCacheField& base,
                          const IndexMap& base_items) {
  if (base_items.empty()) {
    return;
  }
  std::vector<std::optional<std::uint32_t>> map(base.shared_items.size());
  for (std::size_t k = 0; k < group.discrete_map.size(); ++k) {
    if (const std::optional<std::uint32_t> item = mapped(base_items, k); item.has_value() && *item < map.size()) {
      map[*item] = group.discrete_map[k];
    }
  }
  group.discrete_map.clear();
  for (std::size_t n = 0; n < map.size(); ++n) {
    if (!map[n].has_value()) {
      map[n] = static_cast<std::uint32_t>(group.group_items.size());
      group.group_items.push_back(intern_text(cache.mutable_text_storage(), display_string(base.shared_items[n])));
    }
    group.discrete_map.push_back(*map[n]);
  }
}

// Fixes every cell encoding `record` leaves to inference, so a field turning
// shared does not reread another field's numbers as indices.
void pin_cell_encodings(const PivotCache& cache, PivotCacheRecord& record) {
  if (record.cell_is_index.size() >= record.cells.size()) {
    return;
  }
  std::vector<bool> pinned(record.cells.size(), false);
  for (std::size_t fi = 0; fi < pinned.size() && fi < cache.fields().size(); ++fi) {
    pinned[fi] = cell_is_shared_index(record, cache.fields()[fi], fi);
  }
  record.cell_is_index = std::move(pinned);
}

// Points cell `field` of `record` at shared item `index`.
void store_item_index(const PivotCache& cache, PivotCacheRecord& record, std::size_t field, std::uint32_t index) {
  if (record.cells.size() <= field) {
    record.cells.resize(field + 1U, Value::blank());
  }
  pin_cell_encodings(cache, record);
  record.cells[field] = Value::number(static_cast<double>(index));
  record.cell_is_index[field] = true;
  if (field < record.cell_is_date.size()) {
    record.cell_is_date[field] = false;
  }
  // A shared item may view this cell's text, so a later write must not reuse its storage.
  if (field < record.cell_text_slot.size()) {
    record.cell_text_slot[field] = kNoCacheTextSlot;
  }
}

}  // namespace

bool same_header(std::string_view a, std::string_view b) {
  return header_key(a) == header_key(b);
}

std::vector<std::string> refreshed_field_names(const std::vector<std::string>& headers, std::string_view blank_word) {
  std::vector<std::string> names(headers.size());
  std::unordered_set<std::string> taken;
  const auto claim = [&](std::size_t column, const std::string& base) {
    std::string candidate = base;
    for (std::size_t k = 2; taken.count(header_key(candidate)) != 0U; ++k) {
      candidate = base + std::to_string(k);
    }
    taken.insert(header_key(candidate));
    names[column] = std::move(candidate);
  };
  for (std::size_t c = 0; c < headers.size(); ++c) {
    if (!headers[c].empty()) {
      claim(c, headers[c]);
    }
  }
  for (std::size_t c = 0; c < headers.size(); ++c) {
    if (!headers[c].empty()) {
      continue;
    }
    claim(c, std::string(blank_word) + std::to_string(c + 1U));
  }
  return names;
}

namespace {

bool is_source_field(const PivotCacheField& field) {
  return field.is_database_field && !field.formula.has_value();
}

// Old fields matched to the new columns, then the derived fields that stay, numbered after the columns.
struct FieldMapping {
  IndexMap field_map;
  std::vector<std::optional<std::size_t>> column_source;
  std::vector<std::size_t> derived_source;
  std::uint32_t next = 0;
};

FieldMapping map_refreshed_fields(const std::vector<PivotCacheField>& old_fields, const std::vector<std::string>& names,
                                  const RefreshSource& source) {
  const std::size_t old_count = old_fields.size();
  const std::uint32_t columns = source.columns;
  FieldMapping mapping;
  IndexMap& field_map = mapping.field_map;
  // Old database fields meet the new columns by name.
  std::unordered_map<std::string, std::size_t> old_by_name;
  for (std::size_t i = 0; i < old_count; ++i) {
    if (is_source_field(old_fields[i])) {
      old_by_name.emplace(header_key(old_fields[i].name), i);
    }
  }
  field_map.resize(old_count);
  mapping.column_source.resize(columns);
  for (std::uint32_t c = 0; c < columns; ++c) {
    const auto it = old_by_name.find(header_key(names[c]));
    if (it != old_by_name.end() && !field_map[it->second].has_value()) {
      field_map[it->second] = c;
      mapping.column_source[c] = it->second;
    }
  }
  // Calculated fields stay; a group field stays while its base does.
  std::vector<bool> keep(old_count, false);
  for (std::size_t i = 0; i < old_count; ++i) {
    keep[i] = is_source_field(old_fields[i]) ? field_map[i].has_value() : old_fields[i].formula.has_value();
  }
  // A source column holding anything but dates (blanks aside) no longer carries a date group.
  const auto column_holds_only_dates = [&](std::uint32_t c) {
    for (std::size_t r = 0; r < source.rows; ++r) {
      const std::size_t at = r * columns + c;
      const bool blank = at >= source.cells.size() || source.cells[at].is_blank();
      if (!blank && !(source.cells[at].is_number() && flag_at(source.cell_is_date, at))) {
        return false;
      }
    }
    return true;
  };
  for (bool grew = true; grew;) {
    grew = false;
    for (std::size_t i = 0; i < old_count; ++i) {
      const std::optional<FieldGroup>& group = old_fields[i].field_group;
      if (!keep[i] && !is_source_field(old_fields[i]) && group.has_value() && group->base.has_value() &&
          *group->base < old_count && *group->base != i && keep[*group->base] &&
          !(is_date_range(*group) && field_map[*group->base].has_value() &&
            !column_holds_only_dates(static_cast<std::uint32_t>(*field_map[*group->base])))) {
        keep[i] = true;
        grew = true;
      }
    }
  }
  mapping.next = columns;
  for (std::size_t i = 0; i < old_count; ++i) {
    if (!is_source_field(old_fields[i]) && keep[i]) {
      field_map[i] = mapping.next++;
      mapping.derived_source.push_back(i);
    }
  }
  return mapping;
}

// Shared items stay on axis fields, discrete and numeric group bases and fields with calculated items.
std::vector<bool> fields_keeping_shared_items(const std::vector<PivotCacheField>& old_fields,
                                              const RefreshContext& context) {
  const std::size_t old_count = old_fields.size();
  std::vector<bool> shared(old_count, false);
  for (std::size_t i = 0; i < old_count; ++i) {
    shared[i] = shared[i] || flag_at(context.axis_fields, i) || any_set(old_fields[i].shared_item_is_calculated);
    const std::optional<FieldGroup>& group = old_fields[i].field_group;
    const bool keeps_base_items = group.has_value() && (group->kind == GroupKind::Discrete ||
                                                        (group->kind == GroupKind::Range && !is_date_range(*group)));
    if (keeps_base_items && group->base.has_value() && *group->base < old_count) {
      shared[*group->base] = true;
    }
  }
  return shared;
}

// One source column's values, its date flags, and the values the hints read (a picture as its caption text).
struct ColumnInput {
  const std::vector<Value>& values;
  const std::vector<bool>& dates;
  const std::vector<Value>& hint_values;
};

// A column without shared items stores its values inline; inline text still folds to the first spelling of its item.
void fill_inline_column(PivotCache& cache, std::uint32_t c, const ColumnInput& column) {
  std::vector<PivotCacheRecord>& records = cache.mutable_records();
  ItemMap<Value> first_text;
  for (std::size_t r = 0; r < records.size(); ++r) {
    const Value& inline_value = column.hint_values[r];
    if (inline_value.is_text()) {
      const auto first = first_text.emplace(ItemKey{inline_value, false}, Value::blank());
      if (first.second) {
        first.first->second = owned(cache, inline_value);
      }
      records[r].cells[c] = first.first->second;
    } else {
      records[r].cells[c] = owned(cache, inline_value);
    }
    records[r].cell_is_date[c] = column.dates[r];
  }
}

// A column keeping shared items indexes them from its records, then appends the old items the values no longer
// hold, unless the cache purges missing items; old date items the values no longer hold are dropped whatever the
// values are.
// `items` maps the old items into the new list.
void fill_shared_column(PivotCache& cache, std::uint32_t c, const ColumnInput& column, const PivotCacheField& previous,
                        bool keeps_missing, const RefreshContext& context, IndexMap& items) {
  PivotCacheField& field = cache.mutable_fields()[c];
  std::vector<PivotCacheRecord>& records = cache.mutable_records();
  const std::vector<Value>& values = column.values;
  const std::vector<bool>& dates = column.dates;
  ItemMap<std::uint32_t> index_of;
  std::vector<std::size_t> source_pictures;
  for (std::size_t r = 0; r < records.size(); ++r) {
    const auto inserted =
        index_of.emplace(ItemKey{values[r], dates[r]}, static_cast<std::uint32_t>(field.shared_items.size()));
    if (inserted.second) {
      append_item(field, values[r].is_picture() ? Value::blank() : owned(cache, values[r]), dates[r], false, false);
      if (values[r].is_picture()) {
        set_item_picture(field, inserted.first->second, values[r]);
        source_pictures.push_back(inserted.first->second);
      }
    }
    records[r].cells[c] = Value::number(static_cast<double>(inserted.first->second));
    records[r].cell_is_index[c] = true;
  }
  field.items_follow_values = true;
  items.assign(previous.shared_items.size(), std::nullopt);
  std::vector<Value> kept;
  std::vector<bool> kept_dates;
  for (const bool calculated : {false, true}) {
    for (std::size_t k = 0; k < previous.shared_items.size(); ++k) {
      if (flag_at(previous.shared_item_is_calculated, k) != calculated) {
        continue;
      }
      const Value& value = previous.shared_items[k];
      const bool is_date = flag_at(previous.shared_item_is_date, k);
      const auto present = calculated ? index_of.end() : index_of.find(shared_item_key(previous, k));
      if (present != index_of.end()) {
        items[k] = present->second;
      } else if (calculated || (keeps_missing && !is_date)) {
        items[k] = static_cast<std::uint32_t>(field.shared_items.size());
        append_item(field, owned(cache, value), is_date, !calculated, calculated);
        if (k < previous.shared_item_picture.size() && previous.shared_item_picture[k].is_picture()) {
          set_item_picture(field, items[k].value(), previous.shared_item_picture[k]);
        }
        if (!calculated) {
          kept.push_back(value);
          kept_dates.push_back(is_date);
        }
      }
    }
  }
  caption_picture_items(cache, field, source_pictures, context.picture_word);
  apply_kept_items(column.hint_values, dates, kept, kept_dates, context.date1904, field.shared_items_hints);
}

// A kept calculated or group field carries its definition and items over unchanged.
void copy_derived_field(PivotCache& cache, PivotCacheField& field, const PivotCacheField& previous) {
  field.name = previous.name;
  field.num_fmt_id = previous.num_fmt_id;
  field.formula = previous.formula;
  field.is_database_field = false;
  field.shared_items_hints = previous.shared_items_hints;
  field.caption = previous.caption;
  field.extra_attrs = previous.extra_attrs;
  field.trailing_children_xml = previous.trailing_children_xml;
  field.field_group = previous.field_group;
  for (std::size_t k = 0; k < previous.shared_items.size(); ++k) {
    append_item(field, owned(cache, previous.shared_items[k]), flag_at(previous.shared_item_is_date, k),
                flag_at(previous.shared_item_is_missing, k), flag_at(previous.shared_item_is_calculated, k));
  }
}

// Groups: links follow the field map, text moves into the new cache, and
// bounds and maps follow the base's current values.
Expected<void, Error> refresh_groups(RefreshPlan& plan, const IndexMap& field_map, std::uint32_t columns,
                                     const std::vector<std::vector<Value>>& column_values,
                                     const std::vector<std::vector<bool>>& column_dates,
                                     const RefreshContext& context) {
  PivotCache& cache = plan.cache;
  std::vector<PivotCacheField>& fields = cache.mutable_fields();
  const std::size_t old_count = field_map.size();
  const std::size_t next = fields.size();
  std::vector<std::size_t> old_of(next, old_count);
  for (std::size_t i = 0; i < old_count; ++i) {
    if (field_map[i].has_value()) {
      old_of[*field_map[i]] = i;
    }
  }
  for (std::size_t j = 0; j < next; ++j) {
    if (!fields[j].field_group.has_value()) {
      continue;
    }
    FieldGroup& group = *fields[j].field_group;
    for (std::optional<std::uint32_t>* link : {&group.par, &group.base}) {
      if (link->has_value()) {
        *link = mapped(field_map, **link);
      }
    }
    for (Value& item : group.group_items) {
      item = owned(cache, item);
    }
    if (!group.base.has_value() || *group.base >= columns || old_of[j] == old_count) {
      continue;
    }
    const std::uint32_t base = *group.base;
    if (is_date_range(group)) {
      RETURN_IF_ERROR(refresh_date_bounds(cache, group, column_values[base], column_dates[base], context,
                                          plan.remap.items[old_of[j]]));
    } else if (group.kind == GroupKind::Range) {
      // An in-place group's pivot items are its group items, so the group's map replaces its shared-item map.
      RETURN_IF_ERROR(
          refresh_numeric_range(cache, group, column_values[base], context.profile, plan.remap.items[old_of[j]]));
    } else if (group.kind == GroupKind::Discrete && old_of[base] < old_count) {
      const std::size_t old_group_items = group.group_items.size();
      refresh_discrete_map(cache, group, fields[base], plan.remap.items[old_of[base]]);
      IndexMap& group_items = plan.remap.items[old_of[j]];
      group_items.clear();
      for (std::size_t k = 0; k < old_group_items; ++k) {
        group_items.push_back(static_cast<std::uint32_t>(k));
      }
    }
  }
  return Expected<void, Error>::Ok();
}

// Calculated items follow their field, and their area references follow the field and item maps. A formula for part of
// the report goes with the field or the last item it is for, as in Excel, while another formula defines its item.
void remap_calculated_items(const PivotCache& old, RefreshPlan& plan) {
  const IndexMap& field_map = plan.remap.fields;
  std::vector<PivotCalculatedItem> entries;
  std::vector<bool> lost_part;
  for (const PivotCalculatedItem& entry : old.calculated_items()) {
    const std::optional<std::uint32_t> field = mapped(field_map, entry.cache_field_index);
    if (!field.has_value()) {
      continue;
    }
    PivotCalculatedItem moved = entry;
    moved.cache_field_index = *field;
    std::vector<PivotAreaReference> references;
    bool lost = false;
    for (PivotAreaReference reference : moved.area.references) {
      if (reference.field.has_value()) {
        const std::size_t old_field = *reference.field;
        if (old_field != kValuesField) {
          reference.field = mapped(field_map, old_field);
          if (!reference.field.has_value()) {
            lost = true;
            continue;
          }
        }
        if (old_field < plan.remap.items.size() && !plan.remap.items[old_field].empty()) {
          std::vector<std::uint32_t> items;
          for (const std::uint32_t x : reference.items) {
            if (const std::optional<std::uint32_t> item = mapped(plan.remap.items[old_field], x)) {
              items.push_back(*item);
            }
          }
          // A field off the report stores no items; its references keep the field.
          lost = lost || (items.empty() && !reference.items.empty() &&
                          !plan.cache.fields()[*reference.field].shared_items.empty());
          reference.items = std::move(items);
        }
      }
      references.push_back(std::move(reference));
    }
    moved.area.references = std::move(references);
    entries.push_back(std::move(moved));
    lost_part.push_back(lost);
  }
  for (std::size_t e = 0; e < entries.size(); ++e) {
    const std::optional<std::uint32_t> item = detail::entry_item(entries[e]);
    bool defined_elsewhere = false;
    for (std::size_t other = 0; other < entries.size() && item.has_value(); ++other) {
      defined_elsewhere =
          defined_elsewhere || (!lost_part[other] && entries[other].cache_field_index == entries[e].cache_field_index &&
                                detail::entry_item(entries[other]) == item);
    }
    if (!lost_part[e] || !defined_elsewhere) {
      plan.cache.mutable_calculated_items().push_back(entries[e]);
    }
  }
}

}  // namespace

Expected<RefreshPlan, Error> build_refreshed_cache(const PivotCache& old, const RefreshSource& source,
                                                   const RefreshContext& context) {
  const std::vector<PivotCacheField>& old_fields = old.fields();
  const std::size_t old_count = old_fields.size();
  const std::vector<std::string> names = refreshed_field_names(source.headers, context.blank_header_word);
  const std::uint32_t columns = source.columns;
  const FieldMapping mapping = map_refreshed_fields(old_fields, names, source);
  const std::vector<bool> shared = fields_keeping_shared_items(old_fields, context);
  const bool purge_missing = old.missing_items_limit().has_value() && *old.missing_items_limit() == 0U;

  RefreshPlan plan;
  PivotCache& cache = plan.cache;
  cache.copy_definition_from(old);
  std::vector<PivotCacheField>& fields = cache.mutable_fields();
  fields.resize(mapping.next);
  plan.remap.fields = mapping.field_map;
  plan.remap.items.resize(old_count);
  std::vector<PivotCacheRecord>& records = cache.mutable_records();
  records.resize(source.rows);
  for (PivotCacheRecord& record : records) {
    record.cells.assign(columns, Value::blank());
    record.cell_is_index.assign(columns, false);
    record.cell_is_date.assign(columns, false);
  }

  std::vector<std::vector<Value>> column_values(columns);
  std::vector<std::vector<bool>> column_dates(columns);
  for (std::uint32_t c = 0; c < columns; ++c) {
    std::vector<Value>& values = column_values[c];
    std::vector<bool>& dates = column_dates[c];
    values.reserve(source.rows);
    for (std::size_t r = 0; r < source.rows; ++r) {
      const std::size_t at = r * columns + c;
      const Value v = at < source.cells.size() ? source.cells[at] : Value::blank();
      values.push_back(v);
      dates.push_back(v.is_number() && flag_at(source.cell_is_date, at));
    }

    PivotCacheField& field = fields[c];
    field.name = names[c];
    field.num_fmt_id = c < source.num_fmt_ids.size() ? source.num_fmt_ids[c] : 0U;
    // A picture counts as its caption text in the hints.
    std::vector<Value> hint_values = values;
    for (Value& v : hint_values) {
      if (v.is_picture()) {
        v = Value::text(context.picture_word);
      }
    }
    field.shared_items_hints = derive_shared_items_hints(hint_values, dates, context.date1904);
    apply_mixed_date_slots(hint_values, dates, context.date1904, field.shared_items_hints);
    const std::optional<std::size_t> from = mapping.column_source[c];
    if (from.has_value()) {
      const PivotCacheField& previous = old_fields[*from];
      field.caption = previous.caption;
      field.extra_attrs = previous.extra_attrs;
      field.trailing_children_xml = previous.trailing_children_xml;
      field.field_group = previous.field_group;
    }
    const ColumnInput column{values, dates, hint_values};
    if (!from.has_value() || !shared[*from]) {
      fill_inline_column(cache, c, column);
      if (from.has_value() && !old_fields[*from].shared_items.empty()) {
        plan.remap.items[*from].assign(old_fields[*from].shared_items.size(), std::nullopt);
      }
      continue;
    }
    const PivotCacheField& previous = old_fields[*from];
    const bool keeps_missing = !purge_missing || any_set(previous.shared_item_is_calculated);
    fill_shared_column(cache, c, column, previous, keeps_missing, context, plan.remap.items[*from]);
  }

  for (const std::size_t i : mapping.derived_source) {
    copy_derived_field(cache, fields[*mapping.field_map[i]], old_fields[i]);
  }
  RETURN_IF_ERROR(refresh_groups(plan, mapping.field_map, columns, column_values, column_dates, context));
  remap_calculated_items(old, plan);

  plan.remap.names.reserve(mapping.next);
  for (const PivotCacheField& field : fields) {
    plan.remap.names.push_back(field.name);
  }
  return plan;
}

bool share_field_items(PivotCache& cache, std::size_t field) {
  if (field >= cache.fields().size() || cache.records().empty()) {
    return false;
  }
  const PivotCacheField& current = cache.fields()[field];
  if (!current.is_database_field || current.formula.has_value() || !current.shared_items.empty()) {
    return false;
  }
  // The values stay as the source gave them, so a refreshed cache stays refreshed.
  const bool from_source = cache.records_from_source();
  std::vector<PivotCacheRecord>& records = cache.mutable_records();
  PivotCacheField& target = cache.mutable_fields()[field];
  // Every encoding is pinned while the field is still inline, before any item exists.
  for (PivotCacheRecord& record : records) {
    pin_cell_encodings(cache, record);
  }
  ItemMap<std::uint32_t> index_of;
  for (PivotCacheRecord& record : records) {
    const bool indexed = field < record.cell_is_index.size() && record.cell_is_index[field];
    const Value value = indexed || field >= record.cells.size() ? Value::blank() : record.cells[field];
    const bool is_date = value.is_number() && flag_at(record.cell_is_date, field);
    const auto inserted =
        index_of.emplace(ItemKey{value, is_date}, static_cast<std::uint32_t>(target.shared_items.size()));
    if (inserted.second) {
      append_item(target, value, is_date, false, false);
    }
    store_item_index(cache, record, field, inserted.first->second);
  }
  target.items_follow_values = true;
  if (from_source) {
    cache.mark_records_from_source();
  }
  return true;
}

void share_axis_fields(PivotCache& cache, const PivotTable& table) {
  for (std::size_t f = 0; f < table.fields().size(); ++f) {
    if (is_item_axis(table.fields()[f].axis)) {
      share_field_items(cache, f);
    }
  }
}

std::optional<std::uint32_t> find_shared_item(const PivotCacheField& field, const Value& value, bool is_date) {
  const bool date = value.is_number() && is_date;
  for (std::size_t k = 0; k < field.shared_items.size(); ++k) {
    const Value& item = field.shared_items[k];
    if (same_item_key(item, item.is_number() && flag_at(field.shared_item_is_date, k), value, date)) {
      return static_cast<std::uint32_t>(k);
    }
  }
  return std::nullopt;
}

void write_shared_record_value(PivotCache& cache, std::size_t record, std::size_t field, const Value& value,
                               bool is_date) {
  const bool date = value.is_number() && is_date;
  std::optional<std::uint32_t> index = find_shared_item(cache.fields()[field], value, date);
  if (!index.has_value()) {
    const Value stored = owned(cache, value);
    PivotCacheField& target = cache.mutable_fields()[field];
    const std::size_t count = target.shared_items.size();
    // Items listed by hand may carry shorter flag vectors.
    target.shared_item_is_date.resize(count, false);
    target.shared_item_is_missing.resize(count, false);
    target.shared_item_is_calculated.resize(count, false);
    index = static_cast<std::uint32_t>(count);
    append_item(target, stored, date, false, false);
  }
  store_item_index(cache, cache.mutable_records()[record], field, *index);
}

void keep_field_items(PivotField& field, const PivotCacheField& cache_field) {
  const bool in_place = is_in_place_group(cache_field);
  const std::vector<Value>& shared = in_place ? cache_field.field_group->group_items : cache_field.shared_items;
  const auto listed = [&cache_field, in_place](std::size_t k) {
    return in_place ||
           (!flag_at(cache_field.shared_item_is_missing, k) && !flag_at(cache_field.shared_item_is_calculated, k));
  };
  const auto add = [&field](std::size_t k) {
    PivotItem item;
    item.has_cache_index = true;
    item.cache_index = static_cast<std::uint32_t>(k);
    field.items.push_back(std::move(item));
  };
  if (shared.empty()) {
    return;
  }
  if (field.items.empty()) {
    if (!field.marker_items.empty()) {
      return;
    }
    std::vector<std::uint32_t> order;
    if (field.sort.manual || !field.sort.by_field.empty()) {
      for (std::size_t k = 0; k < shared.size(); ++k) {
        order.push_back(static_cast<std::uint32_t>(k));
      }
    } else {
      const auto less = [&cache_field, &shared, in_place](std::uint32_t a, std::uint32_t b) {
        if (in_place) {
          return in_place_group_item_rank(a, shared.size()) < in_place_group_item_rank(b, shared.size());
        }
        return identity_less(
            ItemIdentity{shared[a], shared[a].is_number() && flag_at(cache_field.shared_item_is_date, a)},
            ItemIdentity{shared[b], shared[b].is_number() && flag_at(cache_field.shared_item_is_date, b)});
      };
      sorted_index_order(order, static_cast<std::uint32_t>(shared.size()), make_index_less(less));
      if (!field.sort.ascending) {
        std::reverse(order.begin(), order.end());
      }
    }
    for (const std::uint32_t k : order) {
      if (listed(k)) {
        add(k);
      }
    }
    return;
  }
  // An item without a cache index names a shared item by label, else by position.
  std::vector<bool> used(shared.size(), false);
  for (std::size_t pos = 0; pos < field.items.size(); ++pos) {
    const PivotItem& item = field.items[pos];
    std::size_t target = item.has_cache_index ? item.cache_index : pos;
    if (!item.has_cache_index && !item.name.empty()) {
      for (std::size_t k = 0; k < shared.size(); ++k) {
        if (display_string(shared[k]) == item.name) {
          target = k;
          break;
        }
      }
    }
    if (target < used.size()) {
      used[target] = true;
    }
  }
  for (std::size_t k = 0; k < shared.size(); ++k) {
    if (!used[k] && listed(k)) {
      add(k);
    }
  }
}

void list_axis_field_items(PivotTable& table, const PivotCache& cache) {
  const std::size_t count = std::min(table.fields().size(), cache.fields().size());
  for (std::size_t f = 0; f < count; ++f) {
    PivotField& field = table.mutable_fields()[f];
    if (is_item_axis(field.axis) && field.items.empty()) {
      keep_field_items(field, cache.fields()[f]);
    }
  }
}

}  // namespace formulon::pivot
