// @size-budget: 24 KB

#include "pivot/field_grouping.h"

#include <algorithm>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <cstring>
#include <functional>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_map>
#include <utility>
#include <vector>

#include "eval/text_format/display_text.h"
#include "excel_locale.h"
#include "pivot/date_serial.h"
#include "pivot/field_grouping_internal.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_locale.h"
#include "pivot/pivot_refresh.h"
#include "pivot/pivot_types.h"
#include "pivot/record_access.h"
#include "utils/cancellation_snap.h"
#include "utils/date_time.h"
#include "utils/double_format.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/index_sort.h"
#include "utils/japanese_era.h"
#include "utils/resource_budget.h"
#include "utils/status_macros.h"
#include "value.h"

namespace formulon::pivot {

namespace {

using detail::group_error;
using detail::group_run;
using detail::GroupRun;
using detail::resolve_date_group_bounds;

// The calendar periods of a date group, finest first.
constexpr GroupBy kDatePeriods[] = {GroupBy::Seconds, GroupBy::Minutes,  GroupBy::Hours, GroupBy::Days,
                                    GroupBy::Months,  GroupBy::Quarters, GroupBy::Years};

// One value of a base field and whether its source spelled it as a date.
struct BaseValue {
  Value value;
  bool is_date = false;
};

// The values a base field holds: its shared items, unused ones included, or
// its record cells when it has none.
std::vector<BaseValue> base_values(const PivotCache& cache, std::size_t base) {
  const PivotCacheField& field = cache.fields()[base];
  std::vector<BaseValue> values;
  if (!field.shared_items.empty()) {
    values.reserve(field.shared_items.size());
    for (std::size_t i = 0; i < field.shared_items.size(); ++i) {
      values.push_back({field.shared_items[i], flag_at(field.shared_item_is_date, i)});
    }
    return values;
  }
  values.reserve(cache.records().size());
  for (const PivotCacheRecord& record : cache.records()) {
    values.push_back({cell_value(cache, record, base), flag_at(record.cell_is_date, base)});
  }
  return values;
}

// Era-year label of the day holding `serial`: "令和6年".
std::string era_year_label(double serial, bool date1904, double* key) {
  const date_time::YMD ymd = date_time::legacy_ymd(std::floor(serial), date1904);
  const japanese_era::EraInfo& era = japanese_era::classify_era(ymd.y, ymd.m, ymd.d);
  const int era_year = ymd.y - era.start_year + 1;
  if (key != nullptr) {
    *key = static_cast<double>(era.start_year) * 10000.0 + static_cast<double>(era_year);
  }
  std::string label = era.kanji2;
  label.append(std::to_string(era_year));
  label.append("\xE5\xB9\xB4");  // 年
  return label;
}

// True when `field` is a discrete group whose items are the era years of its
// base's shared items.
bool is_era_year_group(const PivotCache& cache, const PivotCacheField& field, bool date1904) {
  if (!is_group_field(field) || field.field_group->kind != GroupKind::Discrete) {
    return false;
  }
  const FieldGroup& group = *field.field_group;
  const std::size_t base = *group.base;
  if (base >= cache.fields().size()) {
    return false;
  }
  const std::vector<Value>& items = cache.fields()[base].shared_items;
  if (items.empty() || items.size() != group.discrete_map.size()) {
    return false;
  }
  for (std::size_t i = 0; i < items.size(); ++i) {
    const std::uint32_t target = group.discrete_map[i];
    if (!items[i].is_number() || target >= group.group_items.size() || !group.group_items[target].is_text() ||
        group.group_items[target].as_text() != era_year_label(items[i].as_number(), date1904, nullptr)) {
      return false;
    }
  }
  return true;
}

// The values a base field holds, as `base_values`, without the shared items
// the source no longer has.
std::vector<BaseValue> present_base_values(const PivotCache& cache, std::size_t base) {
  const PivotCacheField& field = cache.fields()[base];
  if (field.shared_items.empty()) {
    return base_values(cache, base);
  }
  std::vector<BaseValue> values;
  for (std::size_t i = 0; i < field.shared_items.size(); ++i) {
    if (!flag_at(field.shared_item_is_missing, i)) {
      values.push_back({field.shared_items[i], flag_at(field.shared_item_is_date, i)});
    }
  }
  return values;
}

// Excel's unique-item limit of a pivot field.
// @limit: excel
constexpr std::size_t kMaxFieldItems = 1048576U;

// The longest run of days Excel's Group dialog and object model accept (`By` in 1..32767).
// @limit: excel
constexpr std::uint32_t kMaxDateGroupIntervalDays = 32767U;

// A range of whole settings reads `a-(a+interval-1)` while its upper edge a+interval is at most this,
// so that label keeps 15 digits; past it the range reads `a-(a+interval)` (Mac Excel, per range).
// @limit: excel
constexpr double kMaxIntegerLabelEdge = 1e15;

// A label number is spelled in full up to this many characters, else in exponent form
// (`90000000000000000000` vs `1E+20`, `0.000000000000000043` vs `2.43E-17`).
// @limit: excel
constexpr std::size_t kMaxPlainLabelChars = 20;

// True when start, end and interval of `state` are all whole numbers.
bool whole_settings(const NumericGroupState& state) noexcept {
  return std::floor(state.start) == state.start && std::floor(state.end) == state.end &&
         std::floor(state.interval) == state.interval;
}

// True when every number the base field of `group` holds is whole at 15 significant digits.
bool whole_source(const PivotCache& cache, const FieldGroup& group) {
  if (!group.base.has_value() || *group.base >= cache.fields().size()) {
    return true;
  }
  const std::vector<BaseValue> values = present_base_values(cache, *group.base);
  return std::all_of(values.begin(), values.end(), [](const BaseValue& v) {
    if (!v.value.is_number()) {
      return true;
    }
    const double shown = excel_decimal_view(v.value.as_number(), 15);
    return std::floor(shown) == shown;
  });
}

// Ranges of `state` from the start up to the first edge at or past the end, at least one (also when
// the start follows the end), as a double so an oversized count is caught before any cast.
double numeric_bucket_count(const NumericGroupState& state) noexcept {
  const double span = (state.end - state.start) / state.interval;
  return std::max(1.0, std::ceil(excel_decimal_view(span, 15)));
}

// Edge `k` of `state`'s ranges.
double numeric_edge(const NumericGroupState& state, std::size_t k) noexcept {
  return snapped_add(state.start, static_cast<double>(k) * state.interval);
}

// Label text of one number: 15 significant digits, spelled in full while the magnitude's text fits
// `kMaxPlainLabelChars` (a minus sign is not counted), else in exponent form; `separator` is the
// decimal point.
std::string label_number(double v, char separator) {
  std::string text;
  format_positional(text, v);
  if (text.size() - (v < 0.0 ? 1U : 0U) > kMaxPlainLabelChars) {
    text.clear();
    format_scientific(text, v);
  }
  std::replace(text.begin(), text.end(), '.', separator);
  return text;
}

// Refuses a base index past the cache's fields.
Expected<void, Error> check_cache_field(const PivotCache& cache, std::size_t base) {
  if (base >= cache.fields().size()) {
    return group_error(FormulonErrorCode::kIndexOutOfRange, "no such cache field",
                       "field=" + std::to_string(base) + " count=" + std::to_string(cache.fields().size()));
  }
  return Expected<void, Error>::Ok();
}

// Refuses a base field that is grouped already.
Expected<void, Error> check_not_grouped(const PivotCache& cache, std::size_t base) {
  const std::optional<FieldGroup>& existing = cache.fields()[base].field_group;
  if (existing.has_value() && existing->par.has_value()) {
    return group_error(FormulonErrorCode::kPreconditionFailed, "the field is grouped already",
                       "field=\"" + cache.fields()[base].name + "\"");
  }
  return Expected<void, Error>::Ok();
}

}  // namespace

namespace detail {

Expected<GroupBounds, Error> resolve_date_group_bounds(const PivotCache& cache, std::size_t base,
                                                       const DateGroupSpec& spec, bool date1904) {
  RETURN_IF_ERROR(check_cache_field(cache, base));
  if (spec.periods == 0U || (spec.periods & ~kAllDatePeriods) != 0U) {
    return group_error(FormulonErrorCode::kInvalidArgument, "periods must be a non-empty mask of date periods",
                       "periods=" + std::to_string(spec.periods));
  }
  if (spec.interval_days == 0U || spec.interval_days > kMaxDateGroupIntervalDays) {
    return group_error(FormulonErrorCode::kInvalidArgument, "interval_days must be in 1..32767",
                       "interval_days=" + std::to_string(spec.interval_days));
  }
  if (spec.interval_days > 1U && spec.periods != date_period_bit(GroupBy::Days)) {
    return group_error(FormulonErrorCode::kInvalidArgument, "an interval of several days needs the days period alone",
                       "periods=" + std::to_string(spec.periods));
  }
  if (spec.calendar != CalendarSystem::Gregorian && spec.calendar != CalendarSystem::Japanese) {
    return group_error(FormulonErrorCode::kInvalidArgument, "unknown calendar");
  }
  for (const std::optional<double>& bound : {spec.start, spec.end}) {
    if (bound.has_value() && !is_valid_date_serial(*bound, date1904)) {
      return group_error(FormulonErrorCode::kInvalidArgument, "a date-group bound must be a valid date serial");
    }
  }
  const PivotCacheField& field = cache.fields()[base];
  if (!field.is_database_field) {
    return group_error(FormulonErrorCode::kPreconditionFailed, "date grouping needs a database field",
                       "field=" + std::to_string(base));
  }
  NumberRange range;
  for (const BaseValue& v : base_values(cache, base)) {
    if (!v.value.is_number() || !is_valid_date_serial(v.value.as_number(), date1904) || !v.is_date) {
      return group_error(FormulonErrorCode::kPreconditionFailed,
                         "only a field holding nothing but dates can be grouped", "field=\"" + field.name + "\"");
    }
    range.add(v.value.as_number());
  }
  if (!range.any) {
    return group_error(FormulonErrorCode::kPreconditionFailed, "the field holds no date to group",
                       "field=\"" + field.name + "\"");
  }
  GroupBounds bounds = auto_date_group_bounds(range.lo, range.hi, date1904);
  const SharedItemsHints& hints = field.shared_items_hints;
  if (hints.has_min_date && hints.has_max_date) {
    const std::optional<double> min_date = group_date_serial(hints.min_date, date1904);
    const std::optional<double> max_date = group_date_serial(hints.max_date, date1904);
    if (min_date.has_value() && max_date.has_value()) {
      bounds = GroupBounds{*min_date, *max_date};
    }
  }
  bounds.start = spec.start.value_or(bounds.start);
  bounds.end = spec.end.value_or(bounds.end);
  if (bounds.start > bounds.end) {
    return group_error(FormulonErrorCode::kInvalidArgument, "a date group's start must not follow its end");
  }
  if (spec.interval_days > 1U) {
    RETURN_IF_ERROR(check_group_item_count(day_run_item_count(spec.interval_days, bounds.start, bounds.end),
                                           FormulonErrorCode::kInvalidArgument));
  }
  return bounds;
}

Expected<void, Error> check_group_item_count(double items, FormulonErrorCode code) {
  if (!(items <= static_cast<double>(kMaxFieldItems))) {
    // The demand can exceed any integer type, so it is clamped to what a decimal field prints.
    const double shown = items < 1e18 ? items : 1e18;
    return group_error(code, "the group has more items than a field holds",
                       limit_context("pivot_field_items", static_cast<std::uint64_t>(shown), kMaxFieldItems));
  }
  return Expected<void, Error>::Ok();
}

double day_run_item_count(std::uint32_t interval, double start, double end) noexcept {
  return std::max(1.0, std::ceil((std::floor(end) - std::floor(start)) / static_cast<double>(interval))) + 2.0;
}

Expected<NumericGroupState, Error> resolve_numeric_group(const PivotCache& cache, std::size_t base,
                                                         std::optional<double> start, std::optional<double> end,
                                                         double interval) {
  RETURN_IF_ERROR(check_cache_field(cache, base));
  const PivotCacheField& field = cache.fields()[base];
  if (!std::isfinite(interval) || !(interval > 0.0)) {
    return group_error(FormulonErrorCode::kInvalidArgument, "a numeric group's interval must be finite and positive");
  }
  for (const std::optional<double>& bound : {start, end}) {
    if (bound.has_value() && !std::isfinite(*bound)) {
      return group_error(FormulonErrorCode::kInvalidArgument, "a numeric group's bound must be finite");
    }
  }
  if (!field.is_database_field) {
    return group_error(FormulonErrorCode::kPreconditionFailed, "numeric grouping needs a database field",
                       "field=" + std::to_string(base));
  }
  NumberRange range;
  for (const BaseValue& v : present_base_values(cache, base)) {
    if (!v.value.is_number() || v.is_date) {
      return group_error(FormulonErrorCode::kPreconditionFailed,
                         "only a field holding nothing but numbers can be grouped", "field=\"" + field.name + "\"");
    }
    range.add(v.value.as_number());
  }
  if (!range.any && (!start.has_value() || !end.has_value())) {
    return group_error(FormulonErrorCode::kPreconditionFailed, "the field holds no number to take a bound from",
                       "field=\"" + field.name + "\"");
  }
  NumericGroupState state;
  state.start = start.value_or(range.lo);
  state.end = end.value_or(range.hi);
  state.interval = interval;
  state.auto_start = !start.has_value();
  state.auto_end = !end.has_value();
  if (state.start > state.end) {
    return group_error(FormulonErrorCode::kInvalidArgument, "a numeric group's start must not follow its end");
  }
  RETURN_IF_ERROR(check_group_item_count(numeric_bucket_count(state) + 2.0, FormulonErrorCode::kInvalidArgument));
  return state;
}

std::string group_short_date_text(double serial, bool date1904, ExcelProfile profile) {
  return text_format::format_value_for_builtin_id(Value::number(std::floor(serial)), 14U, date1904, profile).text;
}

std::vector<std::string> date_range_group_labels(GroupBy period, std::uint32_t interval, double start, double end,
                                                 bool date1904, ExcelProfile profile) {
  const auto date_text = [&](double serial) { return group_short_date_text(serial, date1904, profile); };
  std::vector<std::string> labels;
  labels.push_back(date_group_before_label(date_text(start)));
  const double start_day = std::floor(start);
  const double end_day = std::floor(end);
  if (period == GroupBy::Days && interval > 1U) {
    // No run starts on the end day unless the group spans that one day.
    for (double first = start_day; first == start_day || first < end_day; first += static_cast<double>(interval)) {
      const double last = std::min(first + static_cast<double>(interval) - 1.0, end_day);
      labels.push_back(date_group_interval_label(date_text(first), date_text(last)));
    }
  } else if (period == GroupBy::Years) {
    const int last_year = date_time::legacy_ymd(end_day, date1904).y;
    for (int year = date_time::legacy_ymd(start_day, date1904).y; year <= last_year; ++year) {
      labels.push_back(date_group_year_label(year, profile));
    }
  } else {
    for (unsigned index = 0;; ++index) {
      std::string label = date_group_unit_label(period, index, profile);
      if (label.empty()) {
        break;
      }
      labels.push_back(std::move(label));
    }
  }
  labels.push_back(date_group_after_label(date_text(end)));
  return labels;
}

}  // namespace detail

namespace {

Value cache_text(PivotCache& cache, std::string text) {
  cache.mutable_text_storage().push_back(std::move(text));
  return Value::text(cache.mutable_text_storage().back());
}

PivotCacheField group_cache_field(const PivotCache& cache, std::size_t base, GroupBy period, ExcelProfile profile) {
  PivotCacheField field{date_group_field_name(period, cache.fields()[base].name, profile), {}};
  field.is_database_field = false;
  field.num_fmt_id = 0U;
  return field;
}

// The group field of one calendar period, labelled as Excel labels it when
// the group is created.
PivotCacheField range_group_field(PivotCache& cache, std::size_t base, GroupBy period, const DateGroupSpec& spec,
                                  const GroupBounds& bounds, bool date1904, ExcelProfile profile) {
  PivotCacheField field = group_cache_field(cache, base, period, profile);
  FieldGroup group;
  group.base = static_cast<std::uint32_t>(base);
  group.kind = GroupKind::Range;
  group.range.by = period;
  group.range.is_date = true;
  group.range.start_date = group_date_iso(bounds.start, date1904);
  group.range.end_date = group_date_iso(bounds.end, date1904);
  group.range.auto_start = !spec.start.has_value();
  group.range.auto_end = !spec.end.has_value();
  const std::uint32_t interval = period == GroupBy::Days ? spec.interval_days : 1U;
  group.range.interval = static_cast<double>(interval);

  std::vector<std::string> labels =
      detail::date_range_group_labels(period, interval, bounds.start, bounds.end, date1904, profile);
  group.group_items.reserve(labels.size());
  for (std::string& label : labels) {
    group.group_items.push_back(cache_text(cache, std::move(label)));
  }
  field.field_group = std::move(group);
  return field;
}

// Hash agreeing with `Value::operator==`: -0 hashes as 0, and kinds without a cheap payload share one bucket.
struct ExactValueHash {
  std::size_t operator()(const Value& v) const noexcept {
    std::uint64_t payload = 0;
    switch (v.kind()) {
      case ValueKind::Number: {
        const double d = v.as_number() == 0.0 ? 0.0 : v.as_number();
        std::memcpy(&payload, &d, sizeof payload);
        break;
      }
      case ValueKind::Text:
        payload = std::hash<std::string_view>{}(v.as_text());
        break;
      case ValueKind::Bool:
        payload = v.as_boolean() ? 1U : 0U;
        break;
      case ValueKind::Error:
        payload = static_cast<std::uint64_t>(v.as_error());
        break;
      default:
        break;
    }
    return std::hash<std::uint64_t>{}(payload ^ (static_cast<std::uint64_t>(v.kind()) << 56U));
  }
};

// Gives a base field held inline in its records the shared items a discrete
// group maps from: its distinct values in record order, each record then
// naming one by index.
void share_base_items(PivotCache& cache, std::size_t base, bool date1904) {
  std::vector<PivotCacheField>& fields = cache.mutable_fields();
  if (!fields[base].shared_items.empty()) {
    return;
  }
  std::vector<Value> items;
  std::unordered_map<Value, std::size_t, ExactValueHash> index_of;
  for (PivotCacheRecord& record : cache.mutable_records()) {
    pin_cell_encodings(cache, record);
    if (base >= record.cells.size()) {
      continue;
    }
    const Value value = record.cells[base];
    const auto found = index_of.emplace(value, items.size());
    const std::size_t index = found.first->second;
    if (found.second) {
      items.push_back(value);
    }
    record.cells[base] = Value::number(static_cast<double>(index));
    record.cell_is_index[base] = true;
    if (base < record.cell_is_date.size()) {
      record.cell_is_date[base] = false;
    }
  }
  PivotCacheField& field = fields[base];
  detail::NumberRange range;
  for (const Value& item : items) {
    range.add(item.as_number());
  }
  field.shared_item_is_date.assign(items.size(), true);
  field.shared_item_picture.clear();
  field.shared_items = std::move(items);
  SharedItemsHints& h = field.shared_items_hints;
  h = SharedItemsHints{};
  h.has_contains_semi_mixed = true;
  h.has_contains_non_date = true;
  h.has_contains_date = true;
  h.contains_date = true;
  h.has_contains_string = true;
  const GroupBounds bounds = auto_date_group_bounds(range.lo, range.hi, date1904);
  h.has_min_date = true;
  h.min_date = group_date_iso(bounds.start, date1904);
  h.has_max_date = true;
  h.max_date = group_date_iso(bounds.end, date1904);
  h.present = true;
}

// The years group field of the Japanese calendar: the era years the base's
// dates fall in, in date order, as a discrete group.
PivotCacheField era_year_group_field(PivotCache& cache, std::size_t base, bool date1904, ExcelProfile profile) {
  share_base_items(cache, base, date1904);
  PivotCacheField field = group_cache_field(cache, base, GroupBy::Years, profile);
  const std::vector<Value>& items = cache.fields()[base].shared_items;
  struct EraYear {
    double key;
    std::string label;
  };
  std::vector<EraYear> era_years;
  std::vector<double> item_keys(items.size(), 0.0);
  for (std::size_t i = 0; i < items.size(); ++i) {
    std::string label = era_year_label(items[i].as_number(), date1904, &item_keys[i]);
    era_years.push_back({item_keys[i], std::move(label)});
  }
  sort_by_index(era_years, [](const EraYear& a, const EraYear& b) { return a.key < b.key; });
  FieldGroup group;
  group.base = static_cast<std::uint32_t>(base);
  group.kind = GroupKind::Discrete;
  std::vector<double> keys;
  for (EraYear& era_year : era_years) {
    if (!keys.empty() && keys.back() == era_year.key) {
      continue;
    }
    keys.push_back(era_year.key);
    group.group_items.push_back(cache_text(cache, std::move(era_year.label)));
  }
  group.discrete_map.reserve(items.size());
  for (const double key : item_keys) {
    const auto it = std::lower_bound(keys.begin(), keys.end(), key);
    group.discrete_map.push_back(static_cast<std::uint32_t>(it - keys.begin()));
  }
  field.field_group = std::move(group);
  return field;
}

}  // namespace

namespace detail {

Error group_error(FormulonErrorCode code, std::string message, std::string context) {
  return make_error(code, std::move(message), std::move(context));
}

Expected<GroupRun, Error> group_run(const PivotCache& cache, std::size_t base) {
  const std::vector<PivotCacheField>& fields = cache.fields();
  GroupRun run{fields.size(), 0U};
  for (std::size_t fi = 0; fi < fields.size(); ++fi) {
    if (is_group_field(fields[fi]) && *fields[fi].field_group->base == base) {
      run.first = std::min(run.first, fi);
      ++run.count;
    }
  }
  if (run.count != 0U && run.first + run.count != fields.size()) {
    return group_error(FormulonErrorCode::kPreconditionFailed,
                       "the group fields of a field can be removed only while they are the last cache fields",
                       "base=" + std::to_string(base));
  }
  return run;
}

}  // namespace detail

std::uint32_t date_group_periods(const PivotCache& cache, std::size_t base, bool date1904) {
  std::uint32_t mask = 0;
  if (base < cache.fields().size() && is_in_place_date_group(cache.fields()[base])) {
    mask |= date_period_bit(cache.fields()[base].field_group->range.by);
  }
  for (const PivotCacheField& field : cache.fields()) {
    if (!is_group_field(field) || *field.field_group->base != base) {
      continue;
    }
    const FieldGroup& group = *field.field_group;
    if (group.kind == GroupKind::Range && group.range.by != GroupBy::Range) {
      mask |= date_period_bit(group.range.by);
    } else if (is_era_year_group(cache, field, date1904)) {
      mask |= date_period_bit(GroupBy::Years);
    }
  }
  return mask;
}

CalendarSystem date_group_calendar(const PivotCache& cache, std::size_t base, bool date1904) {
  for (const PivotCacheField& field : cache.fields()) {
    if (is_group_field(field) && *field.field_group->base == base && is_era_year_group(cache, field, date1904)) {
      return CalendarSystem::Japanese;
    }
  }
  return CalendarSystem::Gregorian;
}

Expected<std::size_t, Error> group_cache_by_date(PivotCache& cache, std::size_t base, const DateGroupSpec& spec,
                                                 bool date1904, ExcelProfile profile) {
  ASSIGN_OR_RETURN(GroupBounds bounds, resolve_date_group_bounds(cache, base, spec, date1904));
  RETURN_IF_ERROR(check_not_grouped(cache, base));
  const std::size_t first = cache.fields().size();
  for (const GroupBy period : kDatePeriods) {
    if ((spec.periods & date_period_bit(period)) == 0U) {
      continue;
    }
    PivotCacheField field = period == GroupBy::Years && spec.calendar == CalendarSystem::Japanese
                                ? era_year_group_field(cache, base, date1904, profile)
                                : range_group_field(cache, base, period, spec, bounds, date1904, profile);
    cache.mutable_fields().push_back(std::move(field));
  }
  std::optional<FieldGroup>& base_group = cache.mutable_fields()[base].field_group;
  if (!base_group.has_value()) {
    base_group.emplace();
  }
  base_group->par = static_cast<std::uint32_t>(cache.fields().size() - 1U);
  materialize_group_fields(cache, date1904);
  return first;
}

Expected<std::size_t, Error> ungroup_cache_field(PivotCache& cache, std::size_t base) {
  ASSIGN_OR_RETURN(GroupRun run, group_run(cache, base));
  const std::size_t first = run.first;
  if (run.count != 0U) {
    cache.mutable_fields().resize(first);
    for (PivotCacheRecord& record : cache.mutable_records()) {
      record.cells.resize(std::min(record.cells.size(), first), Value::blank());
      record.cell_is_index.resize(std::min(record.cell_is_index.size(), first));
      record.cell_is_date.resize(std::min(record.cell_is_date.size(), first));
      record.cell_text_slot.resize(std::min(record.cell_text_slot.size(), first));
    }
  }
  if (base < cache.fields().size()) {
    std::optional<FieldGroup>& group = cache.mutable_fields()[base].field_group;
    if (group.has_value()) {
      group->par.reset();
      if (!group->base.has_value() && group->kind == GroupKind::None && group->group_items.empty() &&
          group->extra_attrs.empty()) {
        group.reset();
      }
    }
  }
  return run.count;
}

namespace detail {

Expected<void, Error> set_numeric_range(PivotCache& cache, FieldGroup& group, const NumericGroupState& state,
                                        ExcelProfile profile) {
  RETURN_IF_ERROR(check_group_item_count(numeric_bucket_count(state) + 2.0, FormulonErrorCode::kPreconditionFailed));
  const auto buckets = static_cast<std::size_t>(numeric_bucket_count(state));
  std::vector<Value> items;
  items.reserve(buckets + 2U);
  const char separator = locale_facts(profile).decimal_separator;
  const bool whole = whole_settings(state) && whole_source(cache, group);
  std::string lower = label_number(state.start, separator);
  items.push_back(cache_text(cache, "<" + lower));
  for (std::size_t n = 0; n < buckets; ++n) {
    const double a = numeric_edge(state, n);
    const double b = numeric_edge(state, n + 1U);
    std::string upper = label_number(b, separator);
    if (whole && a > -kMaxIntegerLabelEdge && b <= kMaxIntegerLabelEdge) {
      // The last range ends at the end when the end is its upper edge (`110-120`).
      const double shown = n + 1U == buckets && b == state.end ? b : b - 1.0;
      items.push_back(cache_text(cache, lower + "-" + label_number(shown, separator)));
    } else {
      items.push_back(cache_text(cache, lower + "-" + upper));
    }
    lower = std::move(upper);
  }
  items.push_back(cache_text(cache, ">" + lower));
  group.kind = GroupKind::Range;
  group.range = RangeGroup{};
  group.range.start_num = state.start;
  group.range.end_num = state.end;
  group.range.interval = state.interval;
  group.range.auto_start = state.auto_start;
  group.range.auto_end = state.auto_end;
  group.discrete_map.clear();
  group.group_items = std::move(items);
  group.group_item_is_date.clear();
  return Expected<void, Error>::Ok();
}

Expected<std::size_t, Error> group_cache_by_number(PivotCache& cache, std::size_t base, const NumericGroupState& state,
                                                   ExcelProfile profile) {
  RETURN_IF_ERROR(check_not_grouped(cache, base));
  FieldGroup group;
  group.base = static_cast<std::uint32_t>(base);
  RETURN_IF_ERROR(set_numeric_range(cache, group, state, profile));
  cache.mutable_fields()[base].field_group = std::move(group);
  return base;
}

}  // namespace detail

}  // namespace formulon::pivot
