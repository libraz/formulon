//
// Reference formula -> cell rectangles. The formula is resolved to a set of
// areas, never evaluated.

#ifndef FORMULON_CHART_CHART_SOURCE_H_
#define FORMULON_CHART_CHART_SOURCE_H_

#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <vector>

#include "chart/chart_model.h"
#include "utils/error.h"
#include "utils/expected.h"

namespace formulon {

class Sheet;
class Value;
class Workbook;

namespace eval {
class FunctionRegistry;
}

struct ResolvedSource {
  std::vector<SheetRect> areas;  ///< In point order; a parenthesised union keeps its element order.
};

/// Resolves a series / title reference to rectangles through
/// `eval::resolve_reference_areas`, with `kChartNoHostSheet` as its absent host
/// sheet (hidden `_xlchart.v1.N` names resolve like any other). Fails with
/// `kIoChartInvalidReference` where that helper fails.
Expected<ResolvedSource, Error> resolve_chart_source(const Workbook& wb, std::size_t host_sheet,
                                                     std::string_view formula, const eval::FunctionRegistry& registry);

/// `resolve_chart_source` for a `c:f` read from a chart part, which also fails when an area or a defined name
/// in it names no sheet (`[0]!Name` names its own book): Excel leaves such a stored reference unresolved and shows
/// its cache, whatever sheet hosts the chart or scopes the name.
Expected<ResolvedSource, Error> resolve_stored_chart_ref(const Workbook& wb, std::size_t host_sheet,
                                                         std::string_view formula,
                                                         const eval::FunctionRegistry& registry);

/// `resolve_chart_source` for a title, which also refuses an A1 area without its sheet: Excel's title takes a
/// sheet-qualified reference only, where a series reference resolves an unqualified area on the host sheet.
Expected<void, Error> check_chart_title_ref(const Workbook& wb, std::size_t host_sheet, std::string_view formula,
                                            const eval::FunctionRegistry& registry);

/// `formula` in the form Excel stores a chart reference: a reference made only of A1 areas (a union included) is
/// sheet-qualified, an unqualified area taking `host_sheet`, and `$`-absolute, a whole column or row as `$B:$B` /
/// `$2:$2`; other text, and text that does not resolve, comes back unchanged. Unlike a CF or validation range, a
/// chart reference is not anchored to a cell, so no relative form survives.
std::string chart_ref_storage(const Workbook& wb, std::size_t host_sheet, std::string_view formula,
                              const eval::FunctionRegistry& registry);

/// The one-cell rectangle whose number format a series' numbers take: the second cell of the first area as written,
/// a whole column or row untrimmed, else the next area's first cell, else the only cell. `areas` is not empty.
SheetRect chart_format_cell(const std::vector<SheetRect>& areas);

/// Axis geometry of a 2-D category reference: points run along the longer side of
/// the reference as written, and along the series' values when it is square; the
/// other axis holds the levels.
struct CategoryAxis {
  bool down;
  std::uint32_t first;      ///< First point index.
  std::uint32_t last;       ///< Last point index.
  std::uint32_t lvl_first;  ///< First level index.
  std::uint32_t lvl_last;   ///< Last level index.
};

struct ChartCellPos {
  std::size_t sheet;
  std::uint32_t row;
  std::uint32_t col;
};

/// The cells a 2-D category reference reads.
struct CategoryCells {
  std::size_t sheet;
  CategoryAxis axis;                  ///< Spans every level and the points up to the last populated one.
  bool populated;                     ///< False when the reference holds no cell.
  std::vector<std::uint32_t> points;  ///< Point lines, hidden ones dropped.

  ChartCellPos at(std::uint32_t point, std::uint32_t level) const {
    return axis.down ? ChartCellPos{sheet, point, level} : ChartCellPos{sheet, level, point};
  }
};

/// The cells of 2-D category reference `area`, oriented by its untrimmed extent with `square_across` settling a square
/// one; `hide` drops hidden lines. Fails when they exceed the cell budget.
Expected<CategoryCells, Error> category_cells(const Workbook& wb, const SheetRect& area, bool square_across, bool hide);

/// `areas` with whole columns and rows stopped at the sheet's populated extent; an empty extent yields an inverted
/// rectangle (`top > bottom`). Fails when the cells left exceed the cell budget.
Expected<std::vector<SheetRect>, Error> populated_areas(const Workbook& wb, const std::vector<SheetRect>& areas);

/// The cells of a source in point order.
struct SourceCells {
  struct Cell {
    std::uint64_t idx;
    ChartCellPos pos;
  };
  std::vector<Cell> cells;
  std::uint64_t point_count = 0;  ///< Counts the unpopulated tail of a whole column or row too.
  bool had_cells = false;         ///< The reference covered cells before hidden ones were dropped.
};

/// The cells of `areas`, read over their `populated_areas` `trimmed`, column by column. `hide` drops hidden rows and
/// columns and renumbers the rest.
SourceCells source_cells(const Workbook& wb, const std::vector<SheetRect>& areas, const std::vector<SheetRect>& trimmed,
                         bool hide);

/// Whether the series' value reference `values` runs across a row (one area wider than tall), which puts a square
/// category's points across.
bool values_run_across(const std::vector<SheetRect>& values);

/// The value a chart reads from a cell; a picture reads as #VALUE!, as Excel's behaviour over a picture is not
/// modelled.
Value chart_cell_value(const Sheet& sheet, std::uint32_t row, std::uint32_t col);

/// The resource-limit errors for a source that expands past the cell budget / a series past Excel's row count.
Error chart_cell_budget_error(std::uint64_t cells);
Error chart_point_limit_error(std::uint64_t points);

/// Decimal text of a point count or index.
std::string count_text(std::uint64_t n);

}  // namespace formulon

#endif  // FORMULON_CHART_CHART_SOURCE_H_
