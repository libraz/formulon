//
// Refresh of chart caches (`c:numCache` / `c:strCache` / `c:multiLvlStrCache`)
// from the cells their references name, in the form Excel writes on save.

#ifndef FORMULON_CHART_CHART_CACHE_H_
#define FORMULON_CHART_CHART_CACHE_H_

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <vector>

#include "passthrough_part.h"
#include "pugixml.hpp"

namespace formulon {

class Workbook;

/// Chart parts whose caches differ from the cells they reference, with the
/// updated bytes. Parts already in sync, and refs that are `#REF!`, external
/// or unparseable, are left out; so are pivot charts, chartex parts and parts
/// that do not parse. Does not change `wb`.
std::vector<PassthroughPart> refreshed_chart_parts(const Workbook& wb);

/// The number format code of value axis `val_ax` of `plot_area` when linked to its source (`sourceLinked`) over a
/// category plot: that of the first cell of the first series' values, whatever the cell holds, "General" without
/// one. The first cell is the top-left of the reference's first area, so B1 for `$B:$B`. Empty when the axis is
/// not linked, its plot has two value axes (scatter, bubble) or is percent-stacked, or the first series has no
/// values reference that resolves. `host_sheet` is as for `refresh_chart_caches`.
std::optional<std::string> chart_linked_value_format(const Workbook& wb, std::size_t host_sheet,
                                                     const pugi::xml_node& plot_area, const pugi::xml_node& val_ax);

/// Rewrites, in `doc`, the cache of every series reference (`c:tx`, `c:cat`,
/// `c:val`, `c:xVal`, `c:yVal`, `c:bubbleSize`, filtered series included)
/// and of every linked chart or axis title that differs from its cells, and the code of every linked value axis
/// that differs from `chart_linked_value_format`. `host_sheet` is the sheet holding the chart,
/// or `kChartNoHostSheet` for a chartsheet. Returns whether `doc` changed;
/// a pivot chart or chartex `doc` is never changed.
bool refresh_chart_caches(const Workbook& wb, std::size_t host_sheet, pugi::xml_document& doc);

/// The number format code of cell (`row`, `col`) on sheet `sheet` as a chart
/// cache or a linked axis carries it: built-in ids in their en-US codes, the
/// locale's own short date taken for id 14. Empty when the workbook has no
/// cell formats.
std::string chart_cell_format_code(const Workbook& wb, std::size_t sheet, std::uint32_t row, std::uint32_t col);

}  // namespace formulon

#endif  // FORMULON_CHART_CHART_CACHE_H_
