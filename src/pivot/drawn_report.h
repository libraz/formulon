//
// The report Excel keeps as drawn. A table whose cache cannot be laid out
// (`report_kept_as_drawn`) shows the cells read with the file until a
// refresh, and lookups into it answer from those cells. `drawn_result`
// rebuilds that report as a `PivotResult`: the axis hierarchies come from
// the table's `<rowItems>` / `<colItems>` as read, each value from the
// sheet cell its row and column line meet at.

#ifndef FORMULON_PIVOT_DRAWN_REPORT_H_
#define FORMULON_PIVOT_DRAWN_REPORT_H_

#include "pivot/pivot_result.h"
#include "utils/error.h"
#include "utils/expected.h"

namespace formulon {
class Sheet;
namespace pivot {

class PivotCache;
class PivotTable;

/// True when Excel keeps every report on `cache` as drawn: the cache was saved without its records, or
/// it refuses re-layout until a refresh (`cache_refuses_relayout`).
bool report_kept_as_drawn(const PivotCache& cache);

/// The drawn report of `table` on `sheet`. Leaf values, leaf totals and grand totals are read; subtotal
/// and blank lines are not. Errors: `kInvalidArgument` when the line items as read do not describe the
/// table's axes.
Expected<PivotResult, Error> drawn_result(const PivotTable& table, const PivotCache& cache, const Sheet& sheet);

}  // namespace pivot
}  // namespace formulon

#endif  // FORMULON_PIVOT_DRAWN_REPORT_H_
