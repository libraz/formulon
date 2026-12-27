//
// Pivot-table evaluator: given a populated `PivotTable` definition +
// the cache it references, produce a `PivotResult` containing the
// row/col hierarchies, the aggregated values matrix, subtotals, and
// the grand total.
//
// The output structure is declared in `pivot/pivot_result.h`.

#ifndef FORMULON_PIVOT_PIVOT_EVALUATOR_H_
#define FORMULON_PIVOT_PIVOT_EVALUATOR_H_

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string_view>

#include "pivot/filter_engine.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_layout.h"
#include "pivot/pivot_result.h"
#include "pivot/pivot_table.h"
#include "utils/error.h"
#include "utils/expected.h"

namespace formulon::pivot {

/// Evaluates `table` against `cache` and returns the result.
///
/// `options` supplies the locale's label vocabulary. Only the labels an
/// axis node can carry are read here — the placeholder for a blank item —
/// because those are baked into `PivotResult` rather than synthesised by
/// the projection; a caller that also lays the result out passes the same
/// options to `layout` so both sides agree. The default keeps the English
/// vocabulary.
///
/// Calculated fields and items evaluate through `env.formulas`; without a
/// host their cells are blank. Calculated items, and the items of a
/// `showAll` field, are on the axes either way.
///
/// Returns `kEvalPivotMissing` when `table.pivot_cache_id()` does not
/// match `cache.cache_id()`. Returns `kEvalPivotInvalid` when a
/// `PivotDataField::field_index` is out of bounds against
/// `cache.fields()`.
Expected<PivotResult, Error> evaluate(const PivotTable& table, const PivotCache& cache,
                                      const PivotLayoutOptions& options = PivotLayoutOptions{},
                                      const PivotFilterEnv& env = PivotFilterEnv{});

/// A `numFmtId` held as decimal text (`PivotField::number_format`,
/// `PivotDataField::number_format`). Nothing for empty, non-digit or
/// out-of-range text.
std::optional<std::uint16_t> parse_num_fmt_id(std::string_view text);

/// The number formats the numeric items of one field are shown in.
struct ItemNumFmt {
  /// The id an item is shown in; nothing for General.
  std::optional<std::uint16_t> id;
  /// A whole-day item is shown in short date (built-in id 14) instead of `id`.
  bool whole_day_short_date = false;

  /// The id the numeric item `item` is shown in.
  std::optional<std::uint16_t> for_item(double item) const;
};

/// The formats of the numeric items of field `field_index`. The pivot field's
/// id, when its text parses, holds for every item. Otherwise the cache field's
/// id holds only when its code (resolved through `styles` when given, else as
/// a built-in in `profile`'s locale) shows a date or a time, a whole day of a
/// calendar-date code taking short date and an item with a time of a code
/// showing no time of day taking date-time; a number shows General.
ItemNumFmt item_num_fmt(const PivotTable& table, const PivotCache& cache, std::size_t field_index,
                        const StylesTable* styles, ExcelProfile profile);

/// `item_num_fmt` of the field whose display name is `field_name`; General
/// when no field has that name.
ItemNumFmt item_num_fmt(const PivotTable& table, const PivotCache& cache, std::string_view field_name,
                        const StylesTable* styles, ExcelProfile profile);

}  // namespace formulon::pivot

#endif  // FORMULON_PIVOT_PIVOT_EVALUATOR_H_
