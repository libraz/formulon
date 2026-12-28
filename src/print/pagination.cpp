
#include "print/pagination.h"

#include <algorithm>
#include <cassert>
#include <cstddef>
#include <string>
#include <vector>

#include "column_width.h"
#include "print/page_setup.h"
#include "print/print_area.h"
#include "print/sheet_geometry.h"
#include "sheet.h"
#include "sheet_index_error.h"
#include "styles.h"
#include "utils/index_sort.h"
#include "utils/resource_budget.h"
#include "utils/status_macros.h"
#include "workbook.h"

namespace formulon {
namespace print {
namespace {

/// Lower clamp for the effective scale factor (1%). Mirrors Excel's
/// `<pageSetup scale>` minimum so a degenerate `scale="0"` cannot divide
/// the printable area by zero.
constexpr double kMinScaleFactor = 0.01;

/// Divisor turning the `<pageSetup scale>` percentage into a factor.
constexpr double kPercentDivisor = 100.0;

/// Computes the sheet's used range as a single rectangle, walking the
/// populated cells. Returns false when the sheet has no non-blank cell.
bool ComputeUsedRange(const Sheet& sheet, CellRange* out_range) {
  const auto extent = sheet.populated_extent(0U, 0U, Sheet::kMaxRows - 1U, Sheet::kMaxCols - 1U);
  if (!extent.has_value()) {
    return false;
  }
  *out_range = CellRange{extent->first_row, extent->first_col, extent->last_row, extent->last_col};
  return true;
}

/// Returns the bounding box that encloses every rectangle in `ranges`.
/// `ranges` must be non-empty.
CellRange BoundingBox(const std::vector<CellRange>& ranges) {
  CellRange box = ranges.front();
  for (const CellRange& r : ranges) {
    box.first_row = std::min(box.first_row, r.first_row);
    box.first_col = std::min(box.first_col, r.first_col);
    box.last_row = std::max(box.last_row, r.last_row);
    box.last_col = std::max(box.last_col, r.last_col);
  }
  return box;
}

/// Copies, sorts, and de-duplicates the user-placed break IDs for one axis.
/// Persisted automatic breaks are recomputed by the pagination walk and do
/// not enter this lookup set.
std::vector<std::uint32_t> CollectManualBreakIds(const std::vector<ManualBreak>& breaks) {
  std::vector<std::uint32_t> ids;
  ids.reserve(breaks.size());
  for (const ManualBreak& brk : breaks) {
    if (brk.manual) {
      ids.push_back(brk.id);
    }
  }
  sort_ascending(ids);
  ids.erase(std::unique(ids.begin(), ids.end()), ids.end());
  return ids;
}

/// Relative tolerance for the "does this track still fit" comparison.
/// Sized to absorb the accumulated rounding of a few thousand additions
/// while staying far below one track's width.
constexpr double kAxisFitEpsilon = 1e-9;

/// One axis of the break walk.
///
/// `track_sizes[i]` is the size in points of the i-th track of the print
/// area (column or row). `manual_ids` lists sorted unique track indices (absolute, not
/// print-area-relative) that force a break before themselves.
struct AxisInput {
  std::uint32_t first = 0;                                 ///< Absolute index of the first print-area track.
  std::vector<double> track_sizes;                         ///< Per-track size in points (model-scaled).
  const std::vector<std::uint32_t>* manual_ids = nullptr;  ///< Sorted unique manual breaks for this axis.
  double limit_pt = 0.0;                                   ///< Printable body extent for this axis.
  /// Size of the track past the area when the area's edge lists a break, else 0.
  double edge_track_pt = 0.0;
};

/// Walks one axis, accumulating track sizes until the printable limit is
/// reached. Appends the absolute index each break precedes to `out_breaks`
/// and returns the number of pages produced (always >= 1 when the axis has
/// at least one track). `out_page_starts` receives the absolute index of
/// each page's first track, in ascending order. A last page the track past the
/// area (`edge_track_pt`) would overflow also lists a break before that track,
/// which starts no page.
std::uint32_t WalkAxis(const AxisInput& axis, std::vector<std::uint32_t>* out_breaks,
                       std::vector<std::uint32_t>* out_manual_breaks, std::vector<std::uint32_t>* out_page_starts) {
  const std::size_t track_count = axis.track_sizes.size();
  if (track_count == 0) {
    return 0;
  }

  std::uint32_t pages = 1;
  out_page_starts->push_back(axis.first);
  double accumulated = 0.0;
  std::size_t manual_cursor = static_cast<std::size_t>(
      std::lower_bound(axis.manual_ids->begin(), axis.manual_ids->end(), axis.first) - axis.manual_ids->begin());
  for (std::size_t i = 0; i < track_count; ++i) {
    const auto absolute = static_cast<std::uint32_t>(axis.first + i);
    const double size = axis.track_sizes[i];
    while (manual_cursor < axis.manual_ids->size() && (*axis.manual_ids)[manual_cursor] < absolute) {
      ++manual_cursor;
    }
    const bool manual_break =
        i != 0 && manual_cursor < axis.manual_ids->size() && (*axis.manual_ids)[manual_cursor] == absolute;
    // An automatic break fires when adding this track overflows the body
    // and the page already holds at least one track (so a single track
    // wider than the page still occupies one page rather than zero).
    // Relative epsilon: `fit_to_page` sizes the scale so the content total
    // lands exactly on the limit, and a strict comparison then breaks a page
    // on nothing but accumulated rounding -- fitToWidth=1 could report two
    // page-columns. The tolerance is proportional so it stays meaningful at
    // any page size.
    const double slack = axis.limit_pt * kAxisFitEpsilon;
    const bool overflow = i != 0 && accumulated > 0.0 && accumulated + size > axis.limit_pt + slack;
    if (manual_break || overflow) {
      // A manual break belongs to the sheet, an automatic one to the page
      // region that overflowed. Excel reports them accordingly: a manual
      // break shared by two print areas appears once, while each area
      // contributes its own automatic break (`print_pagination.
      // multi_area_row_stacked_col_break` -> v=[3,7,7], where 3 is manual).
      (manual_break ? out_manual_breaks : out_breaks)->push_back(absolute);
      if (manual_break) {
        ++manual_cursor;
      }
      ++pages;
      out_page_starts->push_back(absolute);
      accumulated = 0.0;
    }
    accumulated += size;
  }
  if (axis.edge_track_pt > 0.0 && accumulated + axis.edge_track_pt > axis.limit_pt * (1.0 + kAxisFitEpsilon)) {
    out_breaks->push_back(static_cast<std::uint32_t>(axis.first + track_count));
  }
  return pages;
}

/// The track range one page covers on one axis, with its scaled extent.
struct PageSpan {
  std::uint32_t first = 0;
  std::uint32_t last = 0;
  double extent_pt = 0.0;
};

/// The `<pageSetup scale>` percentage as a factor, floored at the minimum.
double FixedScaleFactor(const PageSetup& setup) {
  return std::max(kMinScaleFactor, static_cast<double>(setup.scale) / kPercentDivisor);
}

/// Computes the uniform scale factor applied to cell sizes.
///
/// When `fit_to_page` is set, derives a factor that shrinks the print
/// area to fit within `fit_to_width` pages horizontally and
/// `fit_to_height` pages vertically (a `fit_to_*` of 0 leaves that axis
/// unconstrained). Otherwise the `<pageSetup scale>` percentage is used.
/// The factor multiplies every cell's point size: a factor below 1.0
/// shrinks cells so more fit per page.
///
/// `area` is the full printable body, before any print-title
/// reservation: repeated titles scale with the data, so they are
/// accounted for in the demand rather than deducted from the supply.
/// `title_*_pt` are their unscaled model sizes, and each page of a
/// multi-page fit reprints them -- so `N` pages carry `N` copies, which
/// is what puts the page count on the title term. With that denominator
/// the resulting factor satisfies `content * factor <= N * (area -
/// title * factor)` exactly, which is the same comparison the axis walk
/// then performs.
double ComputeScaleFactor(const PageSetup& setup, const PrintableArea& area, double total_width_pt,
                          double total_height_pt, double title_width_pt, double title_height_pt) {
  if (!setup.fit_to_page) {
    return FixedScaleFactor(setup);
  }

  double factor = 1.0;
  if (setup.fit_to_width > 0 && total_width_pt > 0.0 && area.width_pt > 0.0) {
    const double pages = static_cast<double>(setup.fit_to_width);
    const double allowed = area.width_pt * pages;
    factor = std::min(factor, allowed / (total_width_pt + title_width_pt * pages));
  }
  if (setup.fit_to_height > 0 && total_height_pt > 0.0 && area.height_pt > 0.0) {
    const double pages = static_cast<double>(setup.fit_to_height);
    const double allowed = area.height_pt * pages;
    factor = std::min(factor, allowed / (total_height_pt + title_height_pt * pages));
  }
  // A fit factor only ever shrinks; Excel never enlarges to fill pages.
  return std::max(kMinScaleFactor, std::min(1.0, factor));
}

/// Fills the page description that depends only on the page setup.
void DescribePage(const SheetPrintSettings& settings, const PageSetup& page_setup, const PrintableArea& page_body,
                  ExcelHost host, PaginationResult* result) {
  const PageMargins& page_margins = settings.page_margins;
  const PaperDimensions paper = resolve_paper_dimensions(page_setup.paper_size, host);
  result->paper.landscape = page_setup.orientation == Orientation::kLandscape;
  result->paper.width_pt = result->paper.landscape ? paper.height_pt : paper.width_pt;
  result->paper.height_pt = result->paper.landscape ? paper.width_pt : paper.height_pt;
  result->paper.known = is_known_paper_size(page_setup.paper_size, host);
  result->margins = MarginsPt{inches_to_points(page_margins.left),   inches_to_points(page_margins.right),
                              inches_to_points(page_margins.top),    inches_to_points(page_margins.bottom),
                              inches_to_points(page_margins.header), inches_to_points(page_margins.footer)};
  result->printable = RectPt{result->margins.left, result->margins.top, page_body.width_pt, page_body.height_pt};
  result->page_order = settings.page_setup.page_order;
  result->scale = page_setup.fit_to_page ? 1.0 : FixedScaleFactor(page_setup);
}

/// The rectangles the page grid is walked over, each with the index into the
/// reported print area it came from. Empty when there is nothing to print.
struct EffectiveAreas {
  std::vector<CellRange> areas;
  std::vector<std::uint32_t> indices;
};

/// Resolves the rectangles to paginate: the declared print area, or the used
/// range when none is declared.
///
/// Excel's `HPageBreaks` / `VPageBreaks` are populated against the
/// *populated* region of the print area, not its full geometric span: a
/// print area whose four corners are blank effectively paginates against
/// the (possibly much smaller) populated bounding box.
EffectiveAreas ResolveEffectiveAreas(const Sheet& sheet, const std::vector<CellRange>& print_area) {
  CellRange used_box;
  const bool has_used_range = ComputeUsedRange(sheet, &used_box);

  EffectiveAreas effective;
  if (print_area.empty()) {
    // No explicit print area: fall back to the used range. An empty
    // sheet with no print area produces no pages.
    if (has_used_range) {
      effective.areas.push_back(used_box);
      effective.indices.push_back(0U);
    }
    return effective;
  }
  // An explicit print area paginates as declared. Intersecting it with
  // the populated box used to look right on cases whose content reaches
  // the area's corners, but `print_matrix.density_col_sparse_only_a`
  // (content in column A only, print area A1:H30) shows Excel breaking
  // at the same columns as the dense case: the declared geometry drives
  // the page grid, not where the cells happen to be.
  //
  // An edge declared at the grid limit is the one exception. A
  // whole-column (`$A:$A`) or whole-row (`$1:$1`) area names no
  // geometry on that axis, and honouring it literally would size the
  // track vectors below -- and the per-area walk that follows them --
  // to all 1,048,576 rows / 16,384 columns. That is multiple megabytes
  // of transient allocation on a routine print area, and
  // `kMaxPaginationPages` cannot hold it back because that check runs
  // after the walk it would have to prevent. Excel trims such an edge
  // to the content, so clip it to the populated box; on a sheet with
  // no populated cell there is nothing to trim to and the rectangle
  // drops out entirely. A rectangle left empty by the clip (its
  // declared start lies past the content) contributes no pages, and a
  // sheet whose rectangles all drop out produces none.
  for (std::size_t area_index = 0; area_index < print_area.size(); ++area_index) {
    const CellRange& r = print_area[area_index];
    CellRange clipped = r;
    if (r.last_row >= a1::kLastRow) {
      if (!has_used_range) {
        continue;
      }
      clipped.last_row = used_box.last_row;
    }
    if (r.last_col >= a1::kLastCol) {
      if (!has_used_range) {
        continue;
      }
      clipped.last_col = used_box.last_col;
    }
    if (clipped.first_row > clipped.last_row || clipped.first_col > clipped.last_col) {
      continue;
    }
    effective.areas.push_back(clipped);
    effective.indices.push_back(static_cast<std::uint32_t>(area_index));
  }
  return effective;
}

/// Excel reserves a title band of at least 5 default rows when print-title
/// rows are enabled: 1, 3 and 5 repeated rows over A1:D40 all break at
/// row 39, which the raw title heights (15 / 45 / 75 pt) cannot produce.
constexpr double kMinTitleReserveRows = 5.0;

/// Model-space size of the repeated print titles.
struct TitleExtent {
  double height = 0.0;
  double width = 0.0;
};

/// The heights of rows [`first`, `last`] in model points, each at its printed
/// extent when `printed` (Mac at 100%, a measured Normal font).
std::vector<double> RowHeightsPt(const Sheet& sheet, std::uint32_t first, std::uint32_t last,
                                 const ColumnWidthModel& column_geometry, bool printed) {
  std::vector<double> heights = row_heights_pt(sheet, first, last, column_geometry);
  if (printed) {
    for (double& height : heights) {
      height = printed_row_extent_pt(height, column_geometry);
    }
  }
  return heights;
}

/// Sums the repeated title rows and columns in model points. `row_heights`
/// and `col_widths_pt` cover `union_box`; titles outside it are measured anew.
TitleExtent MeasureTitles(const Sheet& sheet, const PrintTitles& titles, const CellRange& union_box,
                          const std::vector<double>& row_heights, const std::vector<double>& col_widths_pt,
                          const ColumnWidthModel& column_geometry, double default_row_h, bool printed_rows) {
  TitleExtent extent;
  if (titles.repeat_rows.has_value()) {
    const auto [first, last] = *titles.repeat_rows;
    if (first >= union_box.first_row && last <= union_box.last_row) {
      for (std::uint32_t row = first; row <= last; ++row) {
        extent.height += row_heights[static_cast<std::size_t>(row - union_box.first_row)];
      }
    } else {
      const std::vector<double> title_row_heights = RowHeightsPt(sheet, first, last, column_geometry, printed_rows);
      for (const double height : title_row_heights) {
        extent.height += height;
      }
    }
    // The floor is in model space like the row heights, so it applies before scaling.
    extent.height = std::max(extent.height, kMinTitleReserveRows * default_row_h);
  }
  if (titles.repeat_cols.has_value()) {
    const auto [first, last] = *titles.repeat_cols;
    if (first >= union_box.first_col && last <= union_box.last_col) {
      for (std::uint32_t col = first; col <= last; ++col) {
        extent.width += col_widths_pt[static_cast<std::size_t>(col - union_box.first_col)];
      }
    } else {
      const std::vector<double> title_column_widths = column_widths_chars(sheet, first, last, column_geometry);
      for (const double width : title_column_widths) {
        extent.width += column_chars_to_points(width, column_geometry);
      }
    }
  }
  return extent;
}

/// The track range and scaled extent of each page the walk started on one axis.
std::vector<PageSpan> PagesOfAxis(const AxisInput& axis, const std::vector<std::uint32_t>& starts,
                                  std::uint32_t area_last) {
  std::vector<PageSpan> spans;
  spans.reserve(starts.size());
  for (std::size_t i = 0; i < starts.size(); ++i) {
    PageSpan span;
    span.first = starts[i];
    span.last = i + 1 < starts.size() ? starts[i + 1] - 1U : area_last;
    for (std::uint32_t track = span.first; track <= span.last; ++track) {
      span.extent_pt += axis.track_sizes[track - axis.first];
    }
    spans.push_back(span);
  }
  return spans;
}

/// The axis input for tracks [`first`, `last`] of one area. `model_pt` holds
/// the model size of every union-box track from `box_first` on; each reaches
/// the page multiplied by `scale`.
AxisInput ScaledAxis(const std::vector<double>& model_pt, std::uint32_t box_first, std::uint32_t first,
                     std::uint32_t last, double scale, const std::vector<std::uint32_t>* manual_ids, double limit_pt) {
  // Every effective area lies inside the union box.
  assert(first >= box_first && static_cast<std::size_t>(last - box_first) < model_pt.size());
  AxisInput axis;
  axis.first = first;
  axis.track_sizes.reserve(last - first + 1U);
  for (std::uint32_t track = first; track <= last; ++track) {
    axis.track_sizes.push_back(model_pt[static_cast<std::size_t>(track - box_first)] * scale);
  }
  axis.manual_ids = manual_ids;
  axis.limit_pt = limit_pt;
  return axis;
}

/// Reports the repeated print-title rows and columns on `result`.
void ReportPrintTitles(const PrintTitles& titles, PaginationResult* result) {
  if (titles.repeat_rows.has_value()) {
    result->print_titles.has_rows = true;
    result->print_titles.first_row = titles.repeat_rows->first;
    result->print_titles.last_row = titles.repeat_rows->second;
  }
  if (titles.repeat_cols.has_value()) {
    result->print_titles.has_cols = true;
    result->print_titles.first_col = titles.repeat_cols->first;
    result->print_titles.last_col = titles.repeat_cols->second;
  }
}

/// Appends the pages of one print area, every row span against every column
/// span, with `page_order` deciding which axis runs fastest. Titles take
/// `title_height_pt` / `title_width_pt` of page space ahead of every page
/// that does not already contain them.
void AppendAreaPages(std::uint32_t area_index, const std::vector<PageSpan>& row_spans,
                     const std::vector<PageSpan>& col_spans, const PrintTitles& titles, double title_height_pt,
                     double title_width_pt, PaginationResult* result) {
  const auto append = [&](const PageSpan& rows, const PageSpan& cols) {
    PageLayout page;
    page.area_index = area_index;
    page.first_row = rows.first;
    page.last_row = rows.last;
    page.first_col = cols.first;
    page.last_col = cols.last;
    const bool rows_offset = titles.repeat_rows.has_value() && rows.first > titles.repeat_rows->second;
    const bool cols_offset = titles.repeat_cols.has_value() && cols.first > titles.repeat_cols->second;
    page.origin_x_pt = result->printable.x + (cols_offset ? title_width_pt : 0.0);
    page.origin_y_pt = result->printable.y + (rows_offset ? title_height_pt : 0.0);
    page.width_pt = cols.extent_pt;
    page.height_pt = rows.extent_pt;
    result->pages.push_back(page);
  };
  if (result->page_order == PageOrder::kOverThenDown) {
    for (const PageSpan& rows : row_spans) {
      for (const PageSpan& cols : col_spans) {
        append(rows, cols);
      }
    }
  } else {
    for (const PageSpan& cols : col_spans) {
      for (const PageSpan& rows : row_spans) {
        append(rows, cols);
      }
    }
  }
}

/// Sorts and de-duplicates `manual`, then merges it into `automatic`, sorted.
void MergeManualBreaks(std::vector<std::uint32_t>* automatic, std::vector<std::uint32_t>* manual) {
  sort_ascending(*manual);
  manual->erase(std::unique(manual->begin(), manual->end()), manual->end());
  automatic->insert(automatic->end(), manual->begin(), manual->end());
  sort_ascending(*automatic);
}

/// Flags the manual entries of the merged list. A value that is also an
/// automatic break of another area appears more than once; the first
/// occurrence is the manual one.
std::vector<bool> FlagManualBreaks(const std::vector<std::uint32_t>& all, const std::vector<std::uint32_t>& manual) {
  std::vector<bool> flags(all.size(), false);
  for (const std::uint32_t value : manual) {
    flags[static_cast<std::size_t>(std::lower_bound(all.begin(), all.end(), value) - all.begin())] = true;
  }
  return flags;
}

}  // namespace

Expected<PaginationResult, Error> paginate(const Workbook& wb, std::uint32_t sheet_index) {
  if (sheet_index >= wb.sheet_count()) {
    return sheet_index_out_of_range(sheet_index, wb.sheet_count());
  }
  const Sheet& sheet = wb.sheet(sheet_index);

  // Break math needs the print-layout geometry, not the display one.
  const ColumnWidthModel column_geometry = resolve_column_width_model(wb, wb.excel_profile(), GeometryMode::kPrint);

  // 1. Resolve the print area. The reported `result.print_area` mirrors
  // Excel's `PageSetup.PrintArea` exactly: empty when the workbook
  // defines no print area, even if the sheet has populated cells. The
  // used-range fallback is a *pagination* concern only, not a reporting
  // one, so it lives in a separate `effective_area` used solely to size
  // and walk the page grid below.
  ASSIGN_OR_RETURN(auto area_or, resolve_print_area(wb, sheet_index));
  PaginationResult result;
  result.print_area = area_or;

  // Page description that depends only on the page setup, so it is reported
  // even for a sheet with nothing to print.
  const SheetPrintSettings& settings = sheet.print_settings();
  PageSetup page_setup = settings.page_setup;
  page_setup.paper_size = sheet_paper_size(settings, wb.excel_profile());
  const PrintableArea page_body = compute_printable_area(page_setup, settings.page_margins, wb.excel_profile().host);
  DescribePage(settings, page_setup, page_body, wb.excel_profile().host, &result);

  const EffectiveAreas effective = ResolveEffectiveAreas(sheet, result.print_area);
  if (effective.areas.empty()) {
    return result;
  }
  const std::vector<CellRange>& effective_areas = effective.areas;
  const std::vector<std::uint32_t>& area_indices = effective.indices;

  // Resolve the track geometry once for the union extent, so the walk does
  // not re-scan the layout overrides per track. An override that carries
  // only outline / hidden metadata has no `ht`, so it must retain the sheet
  // default height rather than becoming a 0pt row.
  const CellRange union_box = BoundingBox(effective_areas);
  // Mac lays a row out at its printed extent at 100%; any other scale keeps the model height.
  const bool printed_rows = column_geometry.print_row_extent_pt > 0 && !page_setup.fit_to_page &&
                            page_setup.scale == ooxml_defaults::kPageScalePercent;
  const double default_row_h =
      printed_rows ? printed_row_extent_pt(default_row_height_pt(sheet, column_geometry), column_geometry)
                   : default_row_height_pt(sheet, column_geometry);
  const std::vector<double> row_heights =
      RowHeightsPt(sheet, union_box.first_row, union_box.last_row, column_geometry, printed_rows);
  std::vector<double> col_widths_pt =
      column_widths_chars(sheet, union_box.first_col, union_box.last_col, column_geometry);
  for (double& width : col_widths_pt) {
    width = column_chars_to_points(width, column_geometry);
  }

  // 2. Printable body area is determined once from the page setup.
  PrintableArea body = page_body;

  // Print titles (repeat-rows / repeat-columns) are reprinted on every
  // page, so they steal body extent that is otherwise available for
  // data rows / columns. Their sizes are summed here in model points and
  // converted below, once the scale is known.
  ASSIGN_OR_RETURN(auto titles_or, resolve_print_titles(wb, sheet_index));
  const PrintTitles& titles = titles_or;
  const TitleExtent title_extent =
      MeasureTitles(sheet, titles, union_box, row_heights, col_widths_pt, column_geometry, default_row_h, printed_rows);
  const double title_height = title_extent.height;
  const double title_width = title_extent.width;

  // 3. The model scale factor is shared across every effective area:
  // Excel applies a single sheet-wide `<pageSetup scale>` / `fitToPage`
  // factor, so we size the factor against the union bounding box.
  // Repeated titles are part of what gets scaled onto the page, so a
  // fit factor has to accommodate them alongside the data.
  double union_total_width = 0.0;
  for (double width : col_widths_pt) {
    union_total_width += width;
  }
  double union_total_height = 0.0;
  for (double height : row_heights) {
    union_total_height += height;
  }
  const double scale =
      ComputeScaleFactor(settings.page_setup, body, union_total_width, union_total_height, title_width, title_height);

  // The body is physical page space (paper minus margins); a track is a
  // model size that reaches the page multiplied by `scale`. Repeated
  // titles are printed content and shrink with everything else, so the
  // space they claim on the page is their scaled size. Subtracting the
  // raw model size instead would reserve `1 / scale` times too much
  // band and push data onto later pages -- at scale=50 a five-row title
  // block would claim the page space of ten.
  result.scale = scale;
  ReportPrintTitles(titles, &result);
  const double title_height_pt = title_height * scale;
  const double title_width_pt = title_width * scale;
  body.height_pt = std::max(0.0, body.height_pt - title_height_pt);
  body.width_pt = std::max(0.0, body.width_pt - title_width_pt);

  // 4. Paginate each rectangle independently and aggregate the breaks.
  // Excel's `HPageBreaks` / `VPageBreaks` collections report the union
  // of breaks across all areas; the page count sums across areas.
  std::vector<std::uint32_t> all_h;
  std::vector<std::uint32_t> all_v;
  std::vector<std::uint32_t> manual_h;
  std::vector<std::uint32_t> manual_v;
  // Under fit to page a manual break pages only along an axis whose fit count is 0.
  const bool fit_rows = page_setup.fit_to_page && page_setup.fit_to_height > 0U;
  const bool fit_cols = page_setup.fit_to_page && page_setup.fit_to_width > 0U;
  const std::vector<std::uint32_t> manual_row_ids =
      fit_rows ? std::vector<std::uint32_t>{} : CollectManualBreakIds(settings.manual_row_breaks);
  const std::vector<std::uint32_t> manual_col_ids =
      fit_cols ? std::vector<std::uint32_t>{} : CollectManualBreakIds(settings.manual_col_breaks);
  // Accumulated in 64 bits: one axis can produce a page per grid track, so
  // the per-area product reaches 2^34 and the sum across areas grows past
  // that again. A 32-bit accumulator would wrap and report a count that is
  // simply wrong, with no diagnostic.
  std::uint64_t total_pages = 0;
  // Without a print area, a page that the next row or column past the used range would overflow lists a break
  // before it (Mac Excel 365, at a fixed scale); a print area's edge lists none.
  const bool edge_breaks = result.print_area.empty() && !page_setup.fit_to_page;
  for (std::size_t area = 0; area < effective_areas.size(); ++area) {
    const CellRange& rect = effective_areas[area];
    // Row axis: automatic overflow breaks plus manual row breaks within the
    // area's rows, counted per area.
    AxisInput row_axis = ScaledAxis(row_heights, union_box.first_row, rect.first_row, rect.last_row, scale,
                                    &manual_row_ids, body.height_pt);
    if (edge_breaks && rect.last_row < a1::kLastRow) {
      row_axis.edge_track_pt =
          RowHeightsPt(sheet, rect.last_row + 1U, rect.last_row + 1U, column_geometry, printed_rows)[0] * scale;
    }
    std::vector<std::uint32_t> row_starts;
    const std::uint32_t row_pages = WalkAxis(row_axis, &all_h, &manual_h, &row_starts);

    // Column axis: the same per-area walk against the body width. A wide
    // print area wraps onto further page-columns rather than being clipped at
    // the right margin, and each area's breaks are counted within that area
    // rather than de-duplicated across areas.
    AxisInput col_axis = ScaledAxis(col_widths_pt, union_box.first_col, rect.first_col, rect.last_col, scale,
                                    &manual_col_ids, body.width_pt);
    if (edge_breaks && rect.last_col < a1::kLastCol) {
      const double chars = column_widths_chars(sheet, rect.last_col + 1U, rect.last_col + 1U, column_geometry)[0];
      col_axis.edge_track_pt = column_chars_to_points(chars, column_geometry) * scale;
    }
    std::vector<std::uint32_t> col_starts;
    const std::uint32_t col_pages = WalkAxis(col_axis, &all_v, &manual_v, &col_starts);

    total_pages += static_cast<std::uint64_t>(col_pages) * static_cast<std::uint64_t>(row_pages);
    if (total_pages > kMaxPaginationPages) {
      return make_error(FormulonErrorCode::kSecurityResourceLimit, "Pagination page count exceeds the supported limit",
                        limit_context("print_pages", total_pages, kMaxPaginationPages));
    }

    // Pages of this area: the walk's page starts bound each page's track
    // range. Print areas follow one another.
    AppendAreaPages(area_indices[area], PagesOfAxis(row_axis, row_starts, rect.last_row),
                    PagesOfAxis(col_axis, col_starts, rect.last_col), titles, title_height_pt, title_width_pt, &result);
  }

  // 5. Sort the aggregated break positions. Excel's COM collections are
  // ascending but do repeat across areas: `print_pagination.
  // multi_area_row_stacked_col_break` (two stacked areas that each break
  // before column H) reports v=[3,7,7], one entry per area, so
  // de-duplicating here dropped a break Excel reports.
  MergeManualBreaks(&all_h, &manual_h);
  MergeManualBreaks(&all_v, &manual_v);
  result.h_break_manual = FlagManualBreaks(all_h, manual_h);
  result.v_break_manual = FlagManualBreaks(all_v, manual_v);

  result.h_breaks = std::move(all_h);
  result.v_breaks = std::move(all_v);
  // Bounded by `kMaxPaginationPages` above, so the narrowing is exact.
  result.page_count = static_cast<std::uint32_t>(total_pages);
  return result;
}

}  // namespace print
}  // namespace formulon
