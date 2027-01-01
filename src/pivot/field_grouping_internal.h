#ifndef FORMULON_PIVOT_FIELD_GROUPING_INTERNAL_H_
#define FORMULON_PIVOT_FIELD_GROUPING_INTERNAL_H_

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <vector>

#include "pivot/field_grouping.h"
#include "pivot/pivot_cache.h"
#include "utils/date_time.h"
#include "utils/error.h"
#include "utils/expected.h"

namespace formulon::pivot::detail {

/// An `Error` carrying `code`, `message` and the optional `context`.
Error group_error(FormulonErrorCode code, std::string message, std::string context = {});

/// The smallest and largest number added; both 0 until the first.
struct NumberRange {
  bool any = false;
  double lo = 0.0;
  double hi = 0.0;

  void add(double number) {
    lo = any ? std::min(lo, number) : number;
    hi = any ? std::max(hi, number) : number;
    any = true;
  }
};

/// The calendar day and the seconds into it that `group_date_iso` spells for a serial.
struct GroupInstant {
  date_time::YMD ymd;
  long long seconds;
};

GroupInstant group_date_instant(double serial, bool date1904);

/// Group items over `base` in index order, and whether they are the trailing
/// fields of the cache.
struct GroupRun {
  std::size_t first = 0;
  std::size_t count = 0;
};

Expected<GroupRun, Error> group_run(const PivotCache& cache, std::size_t base);

/// Checks `spec` against the base data and resolves the bounds the group
/// fields take.
Expected<GroupBounds, Error> resolve_date_group_bounds(const PivotCache& cache, std::size_t base,
                                                       const DateGroupSpec& spec, bool date1904);

/// `code` when a range group of `items` items, its before and after items
/// included, would outnumber what a pivot field holds (Excel's unique-item
/// limit), with context `part=pivot_field_items requested=<n> limit=<n>`.
Expected<void, Error> check_group_item_count(double items, FormulonErrorCode code);

/// Items of a group of `interval`-day runs from `start` to `end`, its before
/// and after items included, as `date_range_group_labels` lists them.
double day_run_item_count(std::uint32_t interval, double start, double end) noexcept;

/// Checks a numeric grouping of `base` against its present values and
/// resolves the bounds an empty `start` / `end` takes from them. Errors as
/// `set_numeric_group`, plus `kInvalidArgument` for more group items than a
/// pivot field holds.
Expected<NumericGroupState, Error> resolve_numeric_group(const PivotCache& cache, std::size_t base,
                                                         std::optional<double> start, std::optional<double> end,
                                                         double interval);

/// The settings a numeric range group stores.
NumericGroupState stored_numeric_state(const RangeGroup& range);

/// Makes `group` the numeric range of `state` and regenerates its group items
/// as text in `cache`, as `set_numeric_group` describes them, with
/// `profile`'s decimal separator. Fails with `kPreconditionFailed` for more
/// group items than a pivot field holds, leaving `group` as it was.
Expected<void, Error> set_numeric_range(PivotCache& cache, FieldGroup& group, const NumericGroupState& state,
                                        ExcelProfile profile);

/// The day of `serial` in `profile`'s short-date format (built-in id 14), as a date group's boundary labels show it.
std::string group_short_date_text(double serial, bool date1904, ExcelProfile profile);

/// The group items of a calendar range group by `period` over the days
/// `start` to `end` (`interval` days a bucket for `GroupBy::Days`), labelled
/// in `profile`'s locale: `<start`, the periods, `>end`.
std::vector<std::string> date_range_group_labels(GroupBy period, std::uint32_t interval, double start, double end,
                                                 bool date1904, ExcelProfile profile);

/// Makes database field `base` carry the numeric range group of `state` in
/// place (`base` its own index), its items labelled in `profile`'s locale; the
/// records keep the source values. Returns `base`. `kPreconditionFailed` for a
/// base that a date group already points at.
Expected<std::size_t, Error> group_cache_by_number(PivotCache& cache, std::size_t base, const NumericGroupState& state,
                                                   ExcelProfile profile);

}  // namespace formulon::pivot::detail

#endif  // FORMULON_PIVOT_FIELD_GROUPING_INTERNAL_H_
