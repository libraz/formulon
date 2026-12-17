
#include "print/page_setup.h"

#include <algorithm>
#include <cstddef>

namespace formulon {
namespace print {
namespace {

constexpr double MmToPoints(double mm) noexcept {
  return mm * kPointsPerInch / kMillimetresPerInch;
}

struct PaperSize {
  std::uint32_t code;  // OOXML paperSize (ECMA-376 §18.3.1.63, `ST_PaperSize`)
  PaperDimensions portrait;
};

// JIS B4/B5 are their own standard, distinct from ISO B4/B5.
constexpr PaperSize kPaperSizes[] = {
    {1U, {inches_to_points(8.5), inches_to_points(11.0)}},  // Letter
    {5U, {inches_to_points(8.5), inches_to_points(14.0)}},  // Legal
    {8U, {MmToPoints(297.0), MmToPoints(420.0)}},           // A3
    {9U, {MmToPoints(210.0), MmToPoints(297.0)}},           // A4
    {11U, {MmToPoints(148.0), MmToPoints(210.0)}},          // A5
    {12U, {MmToPoints(257.0), MmToPoints(364.0)}},          // B4 (JIS)
    {13U, {MmToPoints(182.0), MmToPoints(257.0)}},          // B5 (JIS)
    {70U, {MmToPoints(105.0), MmToPoints(148.0)}},          // A6
};
constexpr std::size_t kA4Index = 3U;
static_assert(kPaperSizes[kA4Index].code == 9U, "A4 is the fallback paper");

const PaperSize* FindPaperSize(std::uint32_t code) noexcept {
  for (const PaperSize& paper : kPaperSizes) {
    if (paper.code == code) {
      return &paper;
    }
  }
  return nullptr;
}

}  // namespace

PaperDimensions resolve_paper_dimensions(std::uint32_t paper_size) noexcept {
  const PaperSize* paper = FindPaperSize(paper_size);
  // Unknown printer paper: fall back to A4, the locale default.
  return (paper != nullptr ? paper : &kPaperSizes[kA4Index])->portrait;
}

bool is_known_paper_size(std::uint32_t paper_size) noexcept {
  return FindPaperSize(paper_size) != nullptr;
}

PrintableArea compute_printable_area(const PageSetup& setup, const PageMargins& margins) noexcept {
  const PaperDimensions paper = resolve_paper_dimensions(setup.paper_size);

  double page_width = paper.width_pt;
  double page_height = paper.height_pt;
  if (setup.orientation == Orientation::kLandscape) {
    std::swap(page_width, page_height);
  }

  const double horizontal_margin = inches_to_points(margins.left + margins.right);
  const double vertical_margin = inches_to_points(margins.top + margins.bottom);
  // Excel's `<pageMargins>` stores header / footer as the distance from
  // the page edge to that band, and the top / bottom margins as the
  // distance to the cell body. The bands therefore sit *inside* the
  // margins and steal no body height at the standard preset (header 0.3"
  // inside a 0.75" top margin). Only when a band plus its one-line text
  // strip reaches past its margin does the body give way, which is what
  // setting a header margin larger than the top margin does.
  //
  // Reserving both bands unconditionally cost ~71 pt of body height and
  // broke pages Excel keeps whole: the workbook goldens' row
  // geometry bounds the total reserve at 36.18 pt (print_pagination.
  // tall_table_horizontal_breaks) and no captured case requires any.
  //
  // The strip is sized for the default 11 pt header/footer font at 1.2x
  // line height, ~13.2 pt; 14 pt keeps the body in lockstep with Excel's
  // `Pages.Count`.
  constexpr double kHeaderFooterTextBandPt = 14.0;
  const double header_band = inches_to_points(margins.header);
  const double footer_band = inches_to_points(margins.footer);
  const double top_margin = inches_to_points(margins.top);
  const double bottom_margin = inches_to_points(margins.bottom);
  const double header_encroach =
      header_band > 0.0 ? std::max(0.0, header_band + kHeaderFooterTextBandPt - top_margin) : 0.0;
  const double footer_encroach =
      footer_band > 0.0 ? std::max(0.0, footer_band + kHeaderFooterTextBandPt - bottom_margin) : 0.0;

  PrintableArea area;
  area.width_pt = std::max(0.0, page_width - horizontal_margin);
  area.height_pt = std::max(0.0, page_height - vertical_margin - header_encroach - footer_encroach);
  return area;
}

}  // namespace print
}  // namespace formulon
