
#include "print/page_setup.h"

#include <algorithm>
#include <cstddef>

#include "excel_locale.h"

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

// Windows: sizes as ST_PaperSize defines them, except 12 / 13, which keep the JIS B4 / B5 sizes; 66 (A2) is left out.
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
static_assert(kPaperSizes[kA4Index].code == 9U, "A4 is the Windows fallback paper");

// Mac: the codes Mac Excel lays out on, in whole points as it stores them; 29 / 30 are the Chou #3 / #4 sizes.
constexpr PaperSize kMacPaperSizes[] = {
    {1U, {612.0, 792.0}},  {2U, {612.0, 792.0}},  {3U, {792.0, 1224.0}},  {4U, {1224.0, 792.0}}, {5U, {612.0, 1008.0}},
    {6U, {396.0, 612.0}},  {7U, {522.0, 756.0}},  {8U, {842.0, 1191.0}},  {9U, {595.0, 842.0}},  {10U, {595.0, 842.0}},
    {11U, {420.0, 595.0}}, {70U, {298.0, 420.0}}, {12U, {729.0, 1032.0}}, {13U, {516.0, 729.0}}, {14U, {612.0, 936.0}},
    {20U, {297.0, 684.0}}, {27U, {312.0, 624.0}}, {28U, {459.0, 649.0}},  {34U, {499.0, 709.0}}, {29U, {340.0, 666.0}},
    {30U, {255.0, 581.0}}, {31U, {323.0, 459.0}}, {37U, {279.0, 540.0}},  {43U, {283.0, 420.0}}, {69U, {419.5, 567.0}},
};
constexpr std::size_t kMacLetterIndex = 0U;
static_assert(kMacPaperSizes[kMacLetterIndex].code == 1U, "Letter is the Mac fallback paper");

template <std::size_t N>
const PaperSize* FindPaperSize(const PaperSize (&table)[N], std::uint32_t code) noexcept {
  for (const PaperSize& paper : table) {
    if (paper.code == code) {
      return &paper;
    }
  }
  return nullptr;
}

const PaperSize* FindPaperSize(std::uint32_t code, ExcelHost host) noexcept {
  return host == ExcelHost::kMac365 ? FindPaperSize(kMacPaperSizes, code) : FindPaperSize(kPaperSizes, code);
}

}  // namespace

PaperDimensions resolve_paper_dimensions(std::uint32_t paper_size, ExcelHost host) noexcept {
  if (const PaperSize* paper = FindPaperSize(paper_size, host)) {
    return paper->portrait;
  }
  return host == ExcelHost::kMac365 ? kMacPaperSizes[kMacLetterIndex].portrait : kPaperSizes[kA4Index].portrait;
}

bool is_known_paper_size(std::uint32_t paper_size, ExcelHost host) noexcept {
  return FindPaperSize(paper_size, host) != nullptr;
}

std::uint32_t sheet_paper_size(const SheetPrintSettings& settings, const ExcelProfile& profile) noexcept {
  return settings.page_setup_xml.empty() ? locale_paper_size(profile) : settings.page_setup.paper_size;
}

std::uint32_t locale_paper_size(const ExcelProfile& profile) noexcept {
  return locale_facts(profile).default_paper_size;
}

PrintableArea compute_printable_area(const PageSetup& setup, const PageMargins& margins, ExcelHost host) noexcept {
  const PaperDimensions paper = resolve_paper_dimensions(setup.paper_size, host);

  double page_width = paper.width_pt;
  double page_height = paper.height_pt;
  if (setup.orientation == Orientation::kLandscape) {
    std::swap(page_width, page_height);
  }

  const double horizontal_margin = inches_to_points(margins.left + margins.right);
  const double vertical_margin = inches_to_points(margins.top + margins.bottom);
  // Header / footer margins measure from the page edge and top / bottom margins to the body, so a Windows band takes
  // body height only where it plus its text strip passes its margin. The strip is the 11 pt default font at 1.2x line
  // height, rounded up to 14 pt so the body matches Excel's `Pages.Count`. Mac draws the bands over the margins.
  constexpr double kHeaderFooterTextBandPt = 14.0;
  const bool bands_take_body = host == ExcelHost::kWin365;
  const double header_band = inches_to_points(margins.header);
  const double footer_band = inches_to_points(margins.footer);
  const double top_margin = inches_to_points(margins.top);
  const double bottom_margin = inches_to_points(margins.bottom);
  const double header_encroach =
      bands_take_body && header_band > 0.0 ? std::max(0.0, header_band + kHeaderFooterTextBandPt - top_margin) : 0.0;
  const double footer_encroach =
      bands_take_body && footer_band > 0.0 ? std::max(0.0, footer_band + kHeaderFooterTextBandPt - bottom_margin) : 0.0;

  PrintableArea area;
  area.width_pt = std::max(0.0, page_width - horizontal_margin);
  area.height_pt = std::max(0.0, page_height - vertical_margin - header_encroach - footer_encroach);
  return area;
}

}  // namespace print
}  // namespace formulon
