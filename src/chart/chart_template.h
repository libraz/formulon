//
// Series splitting and XML generation for new charts, and the inverse
// (deriving a chart's data range from its series references).

#ifndef FORMULON_CHART_CHART_TEMPLATE_H_
#define FORMULON_CHART_CHART_TEMPLATE_H_

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <vector>

#include "chart/chart_model.h"
#include "pugixml.hpp"
#include "utils/error.h"
#include "utils/expected.h"

namespace formulon {

class Workbook;

/// One series produced by splitting a source rectangle (reference formulas,
/// empty when the series has none).
struct ChartSeriesRefs {
  std::string name;
  std::string cat;  ///< Scatter: unused (see `x`).
  std::string val;
  std::string x;  ///< Scatter only.
  std::string y;  ///< Scatter only.
};

struct ChartSplit {
  std::vector<ChartSeriesRefs> series;
  ChartSeriesDirection direction = ChartSeriesDirection::kColumns;  ///< Resolved, never kAuto.
  bool header_row = false;
  bool header_column = false;
  /// Position of `series[0]`; the template numbers and colours each series by its position.
  std::uint32_t first_position = 0;
};

/// Splits `source` (a single rectangle; unqualified means `host_sheet`) into
/// series for `kind`, without the whitespace entry drops. Fails with `kIoChartInvalidReference` for a bad source.
Expected<ChartSplit, Error> split_chart_source(const Workbook& wb, std::size_t host_sheet, std::string_view source,
                                               ChartInsertKind kind, ChartSeriesDirection direction,
                                               ChartHeaderMode header_row, ChartHeaderMode header_column);

/// Generates the chart part XML for `options` over an already split source,
/// caches filled from the cells, with automatic colours from colour style
/// `color_style` (a `cs:colorStyle` element).
Expected<std::string, Error> build_chart_xml(const Workbook& wb, const ChartInsertOptions& options,
                                             const ChartSplit& split, const pugi::xml_node& color_style);

/// `build_chart_xml` for a new chart, in the colour style Excel gives one.
Expected<std::string, Error> build_chart_xml(const Workbook& wb, const ChartInsertOptions& options,
                                             const ChartSplit& split);

/// Derives the shared data range of `model`'s series by re-splitting
/// candidate rectangles; unset when the references do not come from one, or
/// one omits its sheet (Excel leaves such a stored reference unresolved).
std::optional<ChartSource> derive_chart_source(const Workbook& wb, std::size_t host_sheet, const ChartModel& model);

/// The `c:title` Excel gives an axis: `text` as rich text, else the automatic title, turned for a vertical axis.
std::string build_axis_title_xml(const Workbook& wb, const std::optional<std::string>& text, bool vertical);

/// The colour style part (`cs:colorStyle`, cycle method) Excel gives a new chart, and falls back to for a
/// styled chart without one.
extern const char* const kDefaultChartColorStyle;

/// The automatic colour that colour style `style` gives series (or pie point) `idx`, as `a:` colour XML: base
/// colour `idx % n` carrying the children of variation `(idx / n) % V`. Empty when `style` has no base colour.
std::string chart_cycle_color(const pugi::xml_node& style, std::size_t idx);

/// Absolute A1 reference to a rectangle on sheet `sheet_name`, in the form
/// Excel writes into `c:f` (`Sheet1!$A$2:$A$5`, `'My Data'!$B$1`).
std::string chart_rect_ref(const std::string& sheet_name, std::uint32_t top, std::uint32_t left, std::uint32_t bottom,
                           std::uint32_t right);

/// True when number format code `code` carries date or time tokens, as Excel judges date categories.
bool chart_is_date_format(std::string_view code);

/// The base unit Excel gives a date axis over category serials `dates`: from the smallest gap between neighbouring
/// dates once sorted, days under 28, months under 365, years otherwise; days for fewer than two dates.
const char* chart_base_time_unit(const std::vector<double>& dates);

/// Appends the `a:ln` in the tx1 tint `lum` percent (e.g. 15 for gridlines, 35 for leader lines).
void append_grey_ln(std::string& x, int lum);

inline const char* chart_ref_tag(ChartRefKind kind) {
  return kChartRefTags[static_cast<int>(kind)];
}

inline const char* chart_cache_tag(ChartRefKind kind) {
  return kChartCacheTags[static_cast<int>(kind)];
}

/// Opening of a data-point element: `<c:dPt><c:idx val="idx"/>`.
inline std::string data_point_open(std::uint32_t idx) {
  return "<c:dPt><c:idx val=\"" + std::to_string(idx) + "\"/>";
}

/// A complete data-point element: the opening, an `invertIfNegative` when `invert_val` is given, `bubble3D` off,
/// then `tail` (further children) before the close.
inline std::string data_point_xml(std::uint32_t idx, const std::optional<std::string_view>& invert_val,
                                  const std::string& tail = std::string()) {
  std::string x = data_point_open(idx);
  if (invert_val) {
    x += "<c:invertIfNegative val=\"";
    x += *invert_val;
    x += "\"/>";
  }
  return x + "<c:bubble3D val=\"0\"/>" + tail + "</c:dPt>";
}

/// Appends the series input `<c:tag>` holding a reference of `kind`: `formula_xml` (the `c:f`, or the filtered form),
/// then an empty cache.
void append_source_ref(std::string& x, std::string_view tag, ChartRefKind kind, const std::string& formula_xml);

/// A `c:spPr` with no fill and no outline.
inline constexpr const char* kNoFillSpPr = "<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln><a:effectLst/></c:spPr>";

/// A series `c:spPr` filled with the automatic colour `idx` of `colors`, its outline off (`ln_attrs`: attributes of
/// `a:ln`).
std::string accent_sppr(const pugi::xml_node& colors, std::size_t idx, const char* ln_attrs = "");

/// `c:majorGridlines` (tx1 15%), or `c:minorGridlines` (tx1 5%), as Excel writes it.
std::string gridlines_xml(bool minor = false);

/// The six `c:show*` flags of a data-label block, all off.
inline constexpr const char* kChartShowFlags =
    "<c:showLegendKey val=\"0\"/><c:showVal val=\"0\"/><c:showCatName val=\"0\"/><c:showSerName val=\"0\"/>"
    "<c:showPercent val=\"0\"/><c:showBubbleSize val=\"0\"/>";

}  // namespace formulon

#endif  // FORMULON_CHART_CHART_TEMPLATE_H_
