//
// Paper geometry for the print/pagination engine.
//
// Maps OOXML `<pageSetup paperSize>` codes to physical sheet dimensions in
// PostScript points (1 inch = 72 points) and derives the printable body
// area after subtracting page margins. The body area is what the
// pagination engine fills with cells when computing page breaks.

#ifndef FORMULON_PRINT_PAGE_SETUP_H_
#define FORMULON_PRINT_PAGE_SETUP_H_

#include <cstdint>

#include "excel_profile.h"
#include "sheet.h"

namespace formulon {
namespace print {

/// PostScript points per inch (the unit physical paper dimensions and
/// margins are reduced to before any layout arithmetic).
inline constexpr double kPointsPerInch = 72.0;

/// Converts inches to points.
constexpr double inches_to_points(double inches) noexcept {
  return inches * kPointsPerInch;
}

/// Millimetres per inch, used to convert ISO (A-series) paper sizes.
inline constexpr double kMillimetresPerInch = 25.4;

/// The printable region of a single physical page, in points.
///
/// `width_pt` / `height_pt` are already orientation-adjusted (landscape
/// swaps the paper's long and short edges) and margin-reduced. They never
/// go negative: oversized margins clamp the body area to zero.
struct PrintableArea {
  double width_pt = 0.0;   ///< Body width available for cell columns, in points.
  double height_pt = 0.0;  ///< Body height available for cell rows, in points.
};

/// The physical dimensions of one paper size, in points, in portrait
/// orientation (short edge as width, long edge as height).
struct PaperDimensions {
  double width_pt = 0.0;   ///< Portrait width (short edge), in points.
  double height_pt = 0.0;  ///< Portrait height (long edge), in points.
};

/// True when `host` lays a sheet out on `paper_size`, i.e. when
/// `resolve_paper_dimensions` does not substitute its fallback paper.
bool is_known_paper_size(std::uint32_t paper_size, ExcelHost host) noexcept;

/// Resolves an OOXML `paperSize` code to the physical portrait dimensions
/// `host` lays it out on.
///
/// Mac: Mac Excel's own 25 codes in whole points (A4 is 595 x 842; 29 and
/// 30 are the Japanese Chou #3 / #4 sizes); any other code lays out on
/// Letter. Windows: 1-65, 67, 68 and 70 (A6), each on its own size (12 and
/// 13 are the JIS B4 / B5 sizes); any other code, 66 (A2) included, lays
/// out on A4.
PaperDimensions resolve_paper_dimensions(std::uint32_t paper_size, ExcelHost host) noexcept;

/// The `paperSize` code a sheet prints on: the one its `<pageSetup>` reads (Letter when the element states none),
/// or the profile locale's paper when the sheet has no `<pageSetup>`.
std::uint32_t sheet_paper_size(const SheetPrintSettings& settings, const ExcelProfile& profile) noexcept;

/// The `paperSize` code of the profile locale's paper, which a chartsheet whose page setup states no paper prints on.
std::uint32_t locale_paper_size(const ExcelProfile& profile) noexcept;

/// Computes the printable body area for a page.
///
/// Takes the paper dimensions for `setup.paper_size`, swaps width and
/// height when `setup.orientation == Orientation::kLandscape`, then
/// subtracts the left+right margins from the width and the top+bottom
/// margins from the height (margins are inches; converted via
/// `kPointsPerInch`). The header and footer bands sit inside the margins:
/// on Windows only the part of a band's text strip that reaches past its
/// margin takes further body height; on Mac a band never does.
PrintableArea compute_printable_area(const PageSetup& setup, const PageMargins& margins, ExcelHost host) noexcept;

}  // namespace print
}  // namespace formulon

#endif  // FORMULON_PRINT_PAGE_SETUP_H_
