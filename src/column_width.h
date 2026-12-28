//
// Column-width model: the stored OOXML column width and the points and pixels
// it lays out at.
//
// Excel stores a column width in character units relative to the Normal
// font's maximum digit width (MDW), padding included (OOXML `<col width>` and
// `defaultColWidth`; Calibri 11 stores the 8.43-character column as
// 9.140625). Every width this module takes or returns is that stored unit,
// except `column_display_chars`, which gives the figure Excel shows. It owns
// the Normal-font resolution, the MDW calibration, and the conversions, in
// two modes:
//
//   * `kDisplay` — the screen figure of the profile's host: on Windows
//     `Range.Width` at 96 DPI, the stored width snapping to whole pixels of
//     the MDW (ECMA-376 §18.3.1.13); on Mac the whole-point layout.
//   * `kPrint` — the figure the pagination break math uses: on Windows the
//     DPI-stable print figure (Calibri 11: 39/7 pt per displayed character
//     plus 27/7 pt padding); on Mac the whole-point screen layout, which Mac
//     Excel paginates with unchanged.
//
// Dimensions come from `font_metrics.h` per Excel host. Windows converts
// through 96-DPI pixels; Mac lays columns out in whole points, one pixel being
// one point. A Normal font outside the host's table falls back to that host's
// Calibri 11 figure and reports `calibrated == false`.
//
// The model also carries the row height of a sheet that declares no default:
// the Normal font's automatic row height on screen, 102/7 pt in print.

#ifndef FORMULON_COLUMN_WIDTH_H_
#define FORMULON_COLUMN_WIDTH_H_

#include <cstdint>
#include <string>

#include "excel_profile.h"

namespace formulon {

/// Points per 96-DPI screen pixel.
inline constexpr double kPointsPerPixel96 = 72.0 / 96.0;

class Sheet;
class Workbook;
struct FontRecord;
struct StylesTable;
struct Theme;

/// Which figure a conversion uses for column widths and the default row height.
enum class GeometryMode : std::int32_t {
  kDisplay = 0,  ///< Screen figure of the profile's host.
  kPrint = 1,    ///< Print-layout figure used by pagination (Mac: the screen figure).
};

/// The character-unit to point conversion for one Normal font and mode.
struct ColumnWidthModel {
  double points_per_char = 0.0;  ///< Points per displayed character (the MDW).
  double padding_pt = 0.0;       ///< Flat per-visible-column padding, in points.
  int max_digit_width_px = 7;    ///< Screen MDW in pixels (Mac: points, a pixel being a point).
  int padding_px = 5;            ///< Screen column padding in pixels (Mac: points).
  /// Font family the dimensions were looked up for: the stored name, or on
  /// Mac the theme's face when the Normal font follows the theme.
  std::string normal_font_name;
  double normal_font_size = 0.0;
  /// False when `(normal_font_name, normal_font_size)` is not a tabulated
  /// calibration point of `host` and its Calibri 11 figure was used instead.
  bool calibrated = true;
  /// Row height, in points, of a sheet without `<sheetFormatPr defaultRowHeight>`.
  double row_height_pt = 0.0;
  /// True when `row_height_pt` supersedes a stated `defaultRowHeight` that
  /// lacks `customHeight`: a Mac display model whose Normal font has a
  /// measured row height.
  bool replaces_stated_row_height = false;
  /// Mac print: the page extent of a row as tall as the Normal font's automatic height `font_row_height_pt`; 0
  /// where that face and size are unmeasured, leaving rows at their model height.
  int print_row_extent_pt = 0;
  double font_row_height_pt = 0.0;
  ExcelHost host = ExcelHost::kWin365;  ///< Host whose table the model uses.
  const char* platform = "win";         ///< `"win"` or `"mac"`, spelling of `host`.
};

/// Resolves the workbook's Normal-style font: the `"Normal"` cell style's
/// font, else `fonts[0]`. Returns `nullptr` only when `styles.fonts` is empty.
const FontRecord* resolve_normal_font(const StylesTable& styles);

/// Builds the conversion model for `styles`' Normal font in `mode` under
/// `profile`. An empty font table yields the host's Calibri 11 model with
/// `calibrated == false`. `theme` supplies the face of a Mac Normal font that
/// follows the theme.
ColumnWidthModel resolve_column_width_model(const StylesTable& styles, const Theme& theme, ExcelProfile profile,
                                            GeometryMode mode);

/// As above for a workbook's own styles and theme; the theme part is parsed
/// only when a Mac Normal font follows it.
ColumnWidthModel resolve_column_width_model(const Workbook& wb, ExcelProfile profile, GeometryMode mode);

/// Converts a stored width to points. Zero (a hidden or zero-width column) is
/// exactly zero points.
double column_chars_to_points(double chars, const ColumnWidthModel& model);

/// Inverse of `column_chars_to_points`: the stored width Excel writes for a
/// column of `points` (whole screen pixels, whole points on Mac); zero or
/// negative maps to zero.
double column_points_to_chars(double points, const ColumnWidthModel& model);

/// The stored width Excel keeps for `chars`, on load and on entry: the width of
/// the whole screen pixels it snaps to (the Mac ja-JP Normal font keeps 10.75
/// as 10.7109375). Mac host only; elsewhere, or when the model's font is not
/// calibrated, the width is returned unchanged.
double snap_column_width_chars(double chars, const ColumnWidthModel& model);

/// The width Excel displays for a stored width (`Range.ColumnWidth`, the
/// Column Width box): the whole screen pixels it snaps to, less the padding,
/// in MDW units to two decimals. Columns narrower than one character scale by
/// MDW plus padding instead (Calibri 11: 9.140625 shows as 8.43).
double column_display_chars(double chars, const ColumnWidthModel& model);

/// The sheet's default stored column width: `defaultColWidth`, else the
/// width Excel derives from `baseColWidth` and the Normal font (Windows,
/// Calibri 11, base 8: 9.140625, shown as 8.43). On Mac a sheet that stores
/// no default row height (no `<sheetFormatPr>`) derives it from base 10.
double default_column_width_chars(const Sheet& sheet, const ColumnWidthModel& model);

/// The sheet's default row height in points: the model's `row_height_pt` when
/// no `defaultRowHeight` is stated, or when the stated one lacks `customHeight`
/// and the model `replaces_stated_row_height`; else `defaultRowHeight`.
double default_row_height_pt(const Sheet& sheet, const ColumnWidthModel& model);

/// The page extent of a printed row `height_pt` tall at 100%: the model's
/// row extent in proportion to the automatic height, floored after adding
/// 1/8 pt. `height_pt` unchanged where the model has no `print_row_extent_pt`.
double printed_row_extent_pt(double height_pt, const ColumnWidthModel& model);

}  // namespace formulon

#endif  // FORMULON_COLUMN_WIDTH_H_
