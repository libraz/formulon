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

/// The number format a numeric item of field `field_index` is shown in: the
/// pivot field's id when its text parses, else the cache field's. Nothing for
/// General (`0`) and when neither carries an id.
std::optional<std::uint16_t> item_num_fmt_id(const PivotTable& table, const PivotCache& cache, std::size_t field_index);

/// `item_num_fmt_id` of the field whose display name is `field_name`; nothing
/// when no field has that name.
std::optional<std::uint16_t> item_num_fmt_id(const PivotTable& table, const PivotCache& cache,
                                             std::string_view field_name);

}  // namespace formulon::pivot

#endif  // FORMULON_PIVOT_PIVOT_EVALUATOR_H_
