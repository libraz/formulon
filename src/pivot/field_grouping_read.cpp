// @size-budget: 8 KB
//
// The reading half of field_grouping.h: group items of records, and the settings of stored groups.

#include <algorithm>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>

#include "pivot/date_serial.h"
#include "pivot/field_grouping.h"
#include "pivot/field_grouping_internal.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_types.h"
#include "pivot/record_access.h"
#include "utils/checked_index.h"
#include "utils/date_time.h"
#include "utils/double_format.h"
#include "utils/iso_date.h"
#include "value.h"

namespace formulon::pivot {
namespace {

// The largest days interval a file keeps: Excel opens 4294967295 and saves it back as this.
// @limit: excel
constexpr double kMaxStoredDayInterval = 2147483647.0;

// 1900-03-01, the first serial past Excel's phantom 1900-02-29 (serial 60).
constexpr double kFirstSerialAfterPhantomDay = 61.0;

// Clamps a 1-based in-range group number onto the items between the two
// out-of-range catch-alls.
std::uint32_t inner_item(double number, std::uint32_t last) noexcept {
  const double cap = last >= 2U ? static_cast<double>(last - 1U) : static_cast<double>(last);
  if (!(number >= 1.0)) {
    return 1U;
  }
  return static_cast<std::uint32_t>(std::min(number, cap));
}

// A date group's bound that is absent or unparsable falls back to the bounds
// Excel proposes for the base data.
GroupBounds resolve_bounds(const PivotCache& cache, std::size_t base, const RangeGroup& range, bool date1904) {
  if (const std::optional<GroupBounds> stated = stated_group_bounds(range, date1904)) {
    return *stated;
  }
  const std::optional<double> start = group_date_serial(range.start_date, date1904);
  const std::optional<double> end = group_date_serial(range.end_date, date1904);
  detail::NumberRange data_range;
  for (const PivotCacheRecord& record : cache.records()) {
    const Value v = cell_value(cache, record, base);
    if (!v.is_number() || !is_valid_date_serial(v.as_number(), date1904)) {
      continue;
    }
    // Only date-flagged values take part: a plain number is no date.
    if (!cell_is_date_value(cache, record, base)) {
      continue;
    }
    data_range.add(v.as_number());
  }
  const bool have_data = data_range.any;
  const GroupBounds data = have_data ? auto_date_group_bounds(data_range.lo, data_range.hi, date1904) : GroupBounds{};
  GroupBounds bounds;
  bounds.start = start.has_value() ? *start : data.start;
  bounds.end = end.has_value() ? *end : (have_data ? data.end : bounds.start);
  return bounds;
}

// The base field's shared-item index of `record`'s value, which a discrete
// group's map is keyed by.
std::optional<std::size_t> base_item_index(const PivotCache& cache, const PivotCacheRecord& record, std::size_t base) {
  const PivotCacheField& base_field = cache.fields()[base];
  if (is_group_field(base_field)) {
    const Value v = cell_value(cache, record, base);
    return v.is_number() ? index_from_double(v.as_number(), base_field.field_group->group_items.size()) : std::nullopt;
  }
  if (base < record.cells.size()) {
    const Value& cell = record.cells[base];
    if (cell_is_shared_index(record, base_field, base)) {
      return cell.is_number() ? index_from_double(cell.as_number(), base_field.shared_items.size()) : std::nullopt;
    }
  }
  const Value v = cell_value(cache, record, base);
  for (std::size_t i = 0; i < base_field.shared_items.size(); ++i) {
    if (base_field.shared_items[i] == v) {
      return i;
    }
  }
  return std::nullopt;
}

void store_group_cell(const PivotCache& cache, PivotCacheRecord& record, std::size_t field_index, Value number) {
  const std::size_t field_count = cache.fields().size();
  if (record.cells.size() < field_count) {
    record.cells.resize(field_count, Value::blank());
  }
  record.cells[field_index] = number;
  if (!record.cell_is_index.empty()) {
    pin_cell_encodings(cache, record);
    record.cell_is_index[field_index] = false;
  }
  if (field_index < record.cell_is_date.size()) {
    record.cell_is_date[field_index] = false;
  }
}

}  // namespace

bool is_group_field(const PivotCacheField& field) noexcept {
  return !field.is_database_field && field.field_group.has_value() && field.field_group->base.has_value() &&
         field.field_group->kind != GroupKind::None;
}

bool is_in_place_group(const PivotCacheField& field) noexcept {
  if (!field.is_database_field || !field.field_group.has_value() || !field.field_group->base.has_value()) {
    return false;
  }
  const FieldGroup& group = *field.field_group;
  return group.kind == GroupKind::Range && group.range.is_date == (group.range.by != GroupBy::Range);
}

bool is_in_place_date_group(const PivotCacheField& field) noexcept {
  return is_in_place_group(field) && field.field_group->range.is_date;
}

bool has_group_items(const PivotCacheField& field) noexcept {
  return is_group_field(field) || is_in_place_group(field);
}

Value axis_cell_value(const PivotCache& cache, const PivotCacheRecord& record, std::size_t field_index, bool date1904) {
  const Value value = cell_value(cache, record, field_index);
  if (field_index >= cache.fields().size() || !is_in_place_group(cache.fields()[field_index])) {
    return value;
  }
  const FieldGroup& group = *cache.fields()[field_index].field_group;
  const std::optional<GroupBounds> stated = stated_group_bounds(group.range, date1904);
  const GroupBounds bounds = stated.has_value() ? *stated : resolve_bounds(cache, field_index, group.range, date1904);
  return Value::number(range_group_item_number(group.range, bounds, group.group_items.size(), value, date1904));
}

std::uint32_t in_place_group_item_rank(std::uint32_t item, std::size_t item_count) noexcept {
  if (item == 0U) {
    return 0U;
  }
  if (item_count >= 2U && item == item_count - 1U) {
    return 1U;
  }
  return item + 1U;
}

std::optional<double> group_date_serial(std::string_view iso, bool date1904) noexcept {
  double serial = 0.0;
  if (!date_time::parse_iso_date_serial(iso, &serial)) {
    return std::nullopt;
  }
  if (date1904) {
    return serial - date_time::kDate1904EpochGap;
  }
  // Excel counts these bodies from 1899-12-30 without its phantom 1900-02-29,
  // so 1900-02-28 is serial 60 and the earlier days sit one serial higher.
  return serial < kFirstSerialAfterPhantomDay ? serial + 1.0 : serial;
}

std::optional<GroupBounds> stated_group_bounds(const RangeGroup& range, bool date1904) noexcept {
  if (!range.is_date) {
    return GroupBounds{range.start_num, range.end_num};
  }
  const std::optional<double> start = group_date_serial(range.start_date, date1904);
  const std::optional<double> end = group_date_serial(range.end_date, date1904);
  if (!start.has_value() || !end.has_value()) {
    return std::nullopt;
  }
  return GroupBounds{*start, *end};
}

std::uint32_t range_group_item_number(const RangeGroup& range, const GroupBounds& bounds, std::size_t item_count,
                                      const Value& value, bool date1904) noexcept {
  if (item_count == 0U || !value.is_number()) {
    return 0U;
  }
  const auto last = static_cast<std::uint32_t>(item_count - 1U);
  const double v = value.as_number();
  if (range.by == GroupBy::Range) {
    if (!std::isfinite(v)) {
      return 0U;
    }
    // The end value falls in the last range even below the start; the end test precedes the start test.
    if (v == bounds.end) {
      return inner_item(static_cast<double>(last), last);
    }
    if (v > bounds.end) {
      return last;
    }
    if (v < bounds.start) {
      return 0U;
    }
    const double width = range.interval > 0.0 ? range.interval : 1.0;
    // A quotient within 15 digits of a whole number counts as that number (0.6 by 0.1 from 0.3 is 3).
    return inner_item(std::floor(excel_decimal_view((v - bounds.start) / width, 15)) + 1.0, last);
  }
  if (!is_valid_date_serial(v, date1904)) {
    return 0U;
  }
  if (range.by == GroupBy::Seconds || range.by == GroupBy::Minutes || range.by == GroupBy::Hours) {
    if (v < bounds.start) {
      return 0U;
    }
    if (v > bounds.end) {
      return last;
    }
    const date_time::HMS hms = date_time::hms_from_fraction(v);
    const unsigned unit = range.by == GroupBy::Hours ? hms.h : (range.by == GroupBy::Minutes ? hms.m : hms.s);
    return inner_item(static_cast<double>(unit) + 1.0, last);
  }
  // Day-granular groups compare whole days, so a time on the start or end day
  // stays inside the range.
  const double day = std::floor(v);
  const double start_day = std::floor(bounds.start);
  if (day < start_day) {
    return 0U;
  }
  if (day > std::floor(bounds.end)) {
    return last;
  }
  const date_time::YMD ymd = date_time::legacy_ymd(day, date1904);
  switch (range.by) {
    case GroupBy::Days: {
      if (range.interval > 1.0) {
        return inner_item(std::floor((day - start_day) / std::floor(range.interval)) + 1.0, last);
      }
      const unsigned month = ymd.m >= 1U && ymd.m <= 12U ? ymd.m : 1U;
      return inner_item(static_cast<double>(kLeapDaysBefore[month - 1U] + ymd.d), last);
    }
    case GroupBy::Months:
      return inner_item(static_cast<double>(ymd.m), last);
    case GroupBy::Quarters:
      return inner_item(static_cast<double>((ymd.m + 2U) / 3U), last);
    case GroupBy::Years: {
      if (!is_valid_date_serial(start_day, date1904)) {
        return 0U;
      }
      const int start_year = date_time::legacy_ymd(start_day, date1904).y;
      return inner_item(static_cast<double>(ymd.y - start_year) + 1.0, last);
    }
    default:
      return 0U;
  }
}

std::optional<std::uint32_t> discrete_group_item_number(const FieldGroup& group, std::size_t base_item) noexcept {
  if (group.kind != GroupKind::Discrete || base_item >= group.discrete_map.size()) {
    return std::nullopt;
  }
  return group.discrete_map[base_item];
}

void materialize_group_fields(PivotCache& cache, bool date1904) {
  // Group cells follow from the base's, so records a refresh read stay the source's.
  const bool from_source = cache.records_from_source();
  const std::size_t field_count = cache.fields().size();
  for (std::size_t fi = 0; fi < field_count; ++fi) {
    const PivotCacheField& field = cache.fields()[fi];
    if (!is_group_field(field)) {
      continue;
    }
    const FieldGroup& group = *field.field_group;
    const std::size_t base = *group.base;
    if (base >= field_count || base == fi) {
      continue;
    }
    const GroupBounds bounds =
        group.kind == GroupKind::Range ? resolve_bounds(cache, base, group.range, date1904) : GroupBounds{};
    for (PivotCacheRecord& record : cache.mutable_records()) {
      Value number = Value::blank();
      if (group.kind == GroupKind::Range) {
        number = Value::number(range_group_item_number(group.range, bounds, group.group_items.size(),
                                                       cell_value(cache, record, base), date1904));
      } else if (const std::optional<std::size_t> item = base_item_index(cache, record, base)) {
        if (const std::optional<std::uint32_t> n = discrete_group_item_number(group, *item)) {
          number = Value::number(*n);
        }
      }
      store_group_cell(cache, record, fi, number);
    }
  }
  if (from_source) {
    cache.mark_records_from_source();
  }
}

std::size_t group_base_index(const PivotCache& cache, std::size_t field) noexcept {
  if (field < cache.fields().size() && is_group_field(cache.fields()[field])) {
    return *cache.fields()[field].field_group->base;
  }
  return field;
}

GroupBounds auto_date_group_bounds(double min_serial, double max_serial, bool date1904) noexcept {
  const double day = std::floor(max_serial);
  const double end = max_serial > day ? max_serial : std::min(day + 1.0, last_valid_date_serial(date1904));
  return GroupBounds{min_serial, end};
}

std::string group_date_iso(double serial, bool date1904) {
  const detail::GroupInstant instant = detail::group_date_instant(serial, date1904);
  std::string text;
  append_iso_datetime(text, instant.ymd, instant.seconds);
  return text;
}

namespace detail {

GroupInstant group_date_instant(double serial, bool date1904) {
  double day = std::floor(serial);
  long long seconds = std::llround((serial - day) * static_cast<double>(date_time::kSecondsPerDay));
  if (seconds >= date_time::kSecondsPerDay) {
    day += 1.0;
    seconds -= date_time::kSecondsPerDay;
  }
  // The last representable instant is 9999-12-31T23:59:59.
  if (day > last_valid_date_serial(date1904)) {
    day = last_valid_date_serial(date1904);
    seconds = date_time::kSecondsPerDay - 1;
  }
  // The inverse of `group_date_serial`: serials through 60 name the day before.
  const bool before_phantom = !date1904 && day < kFirstSerialAfterPhantomDay;
  return GroupInstant{date_time::ymd_from_serial(before_phantom ? day - 1.0 : day, date1904), seconds};
}

NumericGroupState stored_numeric_state(const RangeGroup& range) {
  NumericGroupState state;
  state.start = range.start_num;
  state.end = range.end_num;
  state.interval = range.interval;
  state.auto_start = range.auto_start;
  state.auto_end = range.auto_end;
  return state;
}

}  // namespace detail

double load_day_interval(double stored) {
  return stored > kMaxStoredDayInterval ? kMaxStoredDayInterval : stored;
}

std::uint32_t day_interval_count(double interval) {
  return interval >= 1.0 ? static_cast<std::uint32_t>(std::min(interval, kMaxStoredDayInterval)) : 1U;
}

std::optional<DateGroupState> date_group_state(const PivotCache& cache, std::size_t field, bool date1904) {
  const std::size_t base = group_base_index(cache, field);
  DateGroupState state;
  state.periods = date_group_periods(cache, base, date1904);
  if (state.periods == 0U) {
    return std::nullopt;
  }
  state.calendar = date_group_calendar(cache, base, date1904);
  RangeGroup range;
  range.is_date = true;
  for (std::size_t fi = 0; fi < cache.fields().size(); ++fi) {
    const PivotCacheField& candidate = cache.fields()[fi];
    const bool own = fi == base && is_in_place_date_group(candidate);
    if (!own &&
        (!is_group_field(candidate) || *candidate.field_group->base != base ||
         candidate.field_group->kind != GroupKind::Range || candidate.field_group->range.by == GroupBy::Range)) {
      continue;
    }
    range = candidate.field_group->range;
    if (range.by == GroupBy::Days) {
      break;
    }
  }
  if (range.by == GroupBy::Days) {
    state.interval_days = day_interval_count(range.interval);
  }
  // An era-year grouping alone states no bounds and follows the data.
  const GroupBounds bounds = resolve_bounds(cache, base, range, date1904);
  state.start = bounds.start;
  state.end = bounds.end;
  state.auto_start = range.auto_start;
  state.auto_end = range.auto_end;
  return state;
}

std::optional<NumericGroupState> numeric_group_state(const PivotCache& cache, std::size_t field) {
  const std::size_t base = group_base_index(cache, field);
  for (std::size_t fi = 0; fi < cache.fields().size(); ++fi) {
    const PivotCacheField& candidate = cache.fields()[fi];
    const bool own = fi == base && is_in_place_group(candidate);
    if (!own && (!is_group_field(candidate) || *candidate.field_group->base != base)) {
      continue;
    }
    const FieldGroup& group = *candidate.field_group;
    if (group.kind != GroupKind::Range || group.range.is_date || group.range.by != GroupBy::Range) {
      continue;
    }
    return detail::stored_numeric_state(group.range);
  }
  return std::nullopt;
}

}  // namespace formulon::pivot
