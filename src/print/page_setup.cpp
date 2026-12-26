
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

// Portrait sizes as ST_PaperSize defines them, except 12 / 13, which keep the JIS B4 / B5 sizes. 66 (A2) is left
// out: Mac Excel laid it out on the host's default paper (Letter on the measuring host), so it keeps the A4 fallback.
constexpr PaperSize kPaperSizes[] = {
    {1U, {inches_to_points(8.5), inches_to_points(11.0)}},      // Letter
    {2U, {inches_to_points(8.5), inches_to_points(11.0)}},      // Letter small
    {3U, {inches_to_points(11.0), inches_to_points(17.0)}},     // Tabloid
    {4U, {inches_to_points(17.0), inches_to_points(11.0)}},     // Ledger
    {5U, {inches_to_points(8.5), inches_to_points(14.0)}},      // Legal
    {6U, {inches_to_points(5.5), inches_to_points(8.5)}},       // Statement
    {7U, {inches_to_points(7.25), inches_to_points(10.5)}},     // Executive
    {8U, {MmToPoints(297.0), MmToPoints(420.0)}},               // A3
    {9U, {MmToPoints(210.0), MmToPoints(297.0)}},               // A4
    {10U, {MmToPoints(210.0), MmToPoints(297.0)}},              // A4 small
    {11U, {MmToPoints(148.0), MmToPoints(210.0)}},              // A5
    {12U, {MmToPoints(257.0), MmToPoints(364.0)}},              // B4 (JIS)
    {13U, {MmToPoints(182.0), MmToPoints(257.0)}},              // B5 (JIS)
    {14U, {inches_to_points(8.5), inches_to_points(13.0)}},     // Folio
    {15U, {MmToPoints(215.0), MmToPoints(275.0)}},              // Quarto
    {16U, {inches_to_points(10.0), inches_to_points(14.0)}},    // 10 x 14
    {17U, {inches_to_points(11.0), inches_to_points(17.0)}},    // 11 x 17
    {18U, {inches_to_points(8.5), inches_to_points(11.0)}},     // Note
    {19U, {inches_to_points(3.875), inches_to_points(8.875)}},  // #9 envelope
    {20U, {inches_to_points(4.125), inches_to_points(9.5)}},    // #10 envelope
    {21U, {inches_to_points(4.5), inches_to_points(10.375)}},   // #11 envelope
    {22U, {inches_to_points(4.75), inches_to_points(11.0)}},    // #12 envelope
    {23U, {inches_to_points(5.0), inches_to_points(11.5)}},     // #14 envelope
    {24U, {inches_to_points(17.0), inches_to_points(22.0)}},    // C
    {25U, {inches_to_points(22.0), inches_to_points(34.0)}},    // D
    {26U, {inches_to_points(34.0), inches_to_points(44.0)}},    // E
    {27U, {MmToPoints(110.0), MmToPoints(220.0)}},              // DL envelope
    {28U, {MmToPoints(162.0), MmToPoints(229.0)}},              // C5 envelope
    {29U, {MmToPoints(324.0), MmToPoints(458.0)}},              // C3 envelope
    {30U, {MmToPoints(229.0), MmToPoints(324.0)}},              // C4 envelope
    {31U, {MmToPoints(114.0), MmToPoints(162.0)}},              // C6 envelope
    {32U, {MmToPoints(114.0), MmToPoints(229.0)}},              // C65 envelope
    {33U, {MmToPoints(250.0), MmToPoints(353.0)}},              // B4 envelope
    {34U, {MmToPoints(176.0), MmToPoints(250.0)}},              // B5 envelope
    {35U, {MmToPoints(176.0), MmToPoints(125.0)}},              // B6 envelope
    {36U, {MmToPoints(110.0), MmToPoints(230.0)}},              // Italy envelope
    {37U, {inches_to_points(3.875), inches_to_points(7.5)}},    // Monarch envelope
    {38U, {inches_to_points(3.625), inches_to_points(6.5)}},    // 6 3/4 envelope
    {39U, {inches_to_points(14.875), inches_to_points(11.0)}},  // US standard fanfold
    {40U, {inches_to_points(8.5), inches_to_points(12.0)}},     // German standard fanfold
    {41U, {inches_to_points(8.5), inches_to_points(13.0)}},     // German legal fanfold
    {42U, {MmToPoints(250.0), MmToPoints(353.0)}},              // ISO B4
    {43U, {MmToPoints(200.0), MmToPoints(148.0)}},              // Japanese double postcard
    {44U, {inches_to_points(9.0), inches_to_points(11.0)}},     // 9 x 11
    {45U, {inches_to_points(10.0), inches_to_points(11.0)}},    // 10 x 11
    {46U, {inches_to_points(15.0), inches_to_points(11.0)}},    // 15 x 11
    {47U, {MmToPoints(220.0), MmToPoints(220.0)}},              // Invite envelope
    {50U, {inches_to_points(9.275), inches_to_points(12.0)}},   // Letter extra
    {51U, {inches_to_points(9.275), inches_to_points(15.0)}},   // Legal extra
    {52U, {inches_to_points(11.69), inches_to_points(18.0)}},   // Tabloid extra
    {53U, {MmToPoints(236.0), MmToPoints(322.0)}},              // A4 extra
    {54U, {inches_to_points(8.275), inches_to_points(11.0)}},   // Letter transverse
    {55U, {MmToPoints(210.0), MmToPoints(297.0)}},              // A4 transverse
    {56U, {inches_to_points(9.275), inches_to_points(12.0)}},   // Letter extra transverse
    {57U, {MmToPoints(227.0), MmToPoints(356.0)}},              // SuperA/SuperA/A4
    {58U, {MmToPoints(305.0), MmToPoints(487.0)}},              // SuperB/SuperB/A3
    {59U, {inches_to_points(8.5), inches_to_points(12.69)}},    // Letter plus
    {60U, {MmToPoints(210.0), MmToPoints(330.0)}},              // A4 plus
    {61U, {MmToPoints(148.0), MmToPoints(210.0)}},              // A5 transverse
    {62U, {MmToPoints(182.0), MmToPoints(257.0)}},              // JIS B5 transverse
    {63U, {MmToPoints(322.0), MmToPoints(445.0)}},              // A3 extra
    {64U, {MmToPoints(174.0), MmToPoints(235.0)}},              // A5 extra
    {65U, {MmToPoints(201.0), MmToPoints(276.0)}},              // ISO B5 extra
    {67U, {MmToPoints(297.0), MmToPoints(420.0)}},              // A3 transverse
    {68U, {MmToPoints(322.0), MmToPoints(445.0)}},              // A3 extra transverse
    {70U, {MmToPoints(105.0), MmToPoints(148.0)}},              // A6
};
constexpr std::size_t kA4Index = 8U;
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
