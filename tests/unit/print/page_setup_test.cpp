//
// Unit tests for the print paper-geometry layer (`src/print/page_setup`).

#include "print/page_setup.h"

#include <cstdint>

#include "gtest/gtest.h"
#include "sheet.h"

namespace formulon {
namespace print {
namespace {

// Windows paper sizes in points are mm * 72 / 25.4, written out to every digit.

TEST(PageSetupTest, A4PortraitDimensions) {
  const PaperDimensions a4 = resolve_paper_dimensions(/*A4=*/9, ExcelHost::kWin365);
  EXPECT_EQ(a4.width_pt, 595.27559055118115);
  EXPECT_EQ(a4.height_pt, 841.88976377952758);
}

TEST(PageSetupTest, LetterDimensions) {
  const PaperDimensions letter = resolve_paper_dimensions(/*Letter=*/1, ExcelHost::kWin365);
  EXPECT_EQ(letter.width_pt, 612.0);
  EXPECT_EQ(letter.height_pt, 792.0);
}

TEST(PageSetupTest, LegalDimensions) {
  const PaperDimensions legal = resolve_paper_dimensions(/*Legal=*/5, ExcelHost::kWin365);
  EXPECT_EQ(legal.width_pt, 612.0);
  EXPECT_EQ(legal.height_pt, 1008.0);
}

TEST(PageSetupTest, B4JisDimensions) {
  const PaperDimensions b4 = resolve_paper_dimensions(/*B4 JIS=*/12, ExcelHost::kWin365);
  EXPECT_EQ(b4.width_pt, 728.50393700787401);
  EXPECT_EQ(b4.height_pt, 1031.8110236220473);
}

TEST(PageSetupTest, B5JisDimensions) {
  const PaperDimensions b5 = resolve_paper_dimensions(/*B5 JIS=*/13, ExcelHost::kWin365);
  EXPECT_EQ(b5.width_pt, 515.90551181102364);
  EXPECT_EQ(b5.height_pt, 728.50393700787401);
}

TEST(PageSetupTest, UnknownPaperCodeFallsBackToA4) {
  const PaperDimensions unknown = resolve_paper_dimensions(/*nonexistent=*/9999, ExcelHost::kWin365);
  const PaperDimensions a4 = resolve_paper_dimensions(9, ExcelHost::kWin365);
  EXPECT_EQ(unknown.width_pt, a4.width_pt);
  EXPECT_EQ(unknown.height_pt, a4.height_pt);
  EXPECT_FALSE(is_known_paper_size(9999, ExcelHost::kWin365));
  EXPECT_TRUE(is_known_paper_size(15, ExcelHost::kWin365));
}

TEST(PageSetupTest, MacPaperSizesAreWholePoints) {
  struct Case {
    std::uint32_t code;
    double width_pt;
    double height_pt;
  };
  const Case cases[] = {{9U, 595.0, 842.0},  {12U, 729.0, 1032.0}, {13U, 516.0, 729.0},
                        {29U, 340.0, 666.0}, {69U, 419.5, 567.0},  {70U, 298.0, 420.0}};
  for (const Case& c : cases) {
    const PaperDimensions paper = resolve_paper_dimensions(c.code, ExcelHost::kMac365);
    EXPECT_EQ(paper.width_pt, c.width_pt) << c.code;
    EXPECT_EQ(paper.height_pt, c.height_pt) << c.code;
    EXPECT_TRUE(is_known_paper_size(c.code, ExcelHost::kMac365)) << c.code;
  }
}

TEST(PageSetupTest, MacLaysOtherCodesOutOnLetter) {
  for (const std::uint32_t code : {15U, 66U, 999U}) {
    const PaperDimensions paper = resolve_paper_dimensions(code, ExcelHost::kMac365);
    EXPECT_EQ(paper.width_pt, 612.0) << code;
    EXPECT_EQ(paper.height_pt, 792.0) << code;
    EXPECT_FALSE(is_known_paper_size(code, ExcelHost::kMac365)) << code;
  }
}

TEST(PageSetupTest, LandscapeSwapsWidthAndHeight) {
  PageSetup setup;  // Defaults: A4, no margins set yet.
  setup.paper_size = 9;
  PageMargins margins;
  margins.left = margins.right = margins.top = margins.bottom = 0.0;
  margins.header = margins.footer = 0.0;

  setup.orientation = Orientation::kPortrait;
  const PrintableArea portrait = compute_printable_area(setup, margins, ExcelHost::kWin365);

  setup.orientation = Orientation::kLandscape;
  const PrintableArea landscape = compute_printable_area(setup, margins, ExcelHost::kWin365);

  EXPECT_EQ(landscape.width_pt, portrait.height_pt);
  EXPECT_EQ(landscape.height_pt, portrait.width_pt);
}

TEST(PageSetupTest, PrintableAreaSubtractsDefaultMargins) {
  PageSetup setup;
  setup.paper_size = 9;  // A4.
  setup.orientation = Orientation::kPortrait;
  PageMargins margins;  // OOXML defaults: 0.7in sides, 0.75in top/bottom,
                        // 0.3in header/footer.

  const PrintableArea area = compute_printable_area(setup, margins, ExcelHost::kWin365);
  // A4 portrait is 595.28 x 841.89 pt; 1.4in side margin = 100.8 pt and
  // 1.5in top/bottom = 108 pt. The 0.3in header / footer bands sit inside
  // those margins -- 0.3in plus a one-line 14 pt strip is still under the
  // 0.75in margin -- so at the default preset they take no body height.
  EXPECT_EQ(area.width_pt, 494.47559055118114);
  EXPECT_EQ(area.height_pt, 733.88976377952758);
}

TEST(PageSetupTest, PrintableAreaSubtractsCustomMargins) {
  PageSetup setup;
  setup.paper_size = 1;  // Letter, 612 x 792 pt.
  setup.orientation = Orientation::kPortrait;
  PageMargins margins;
  margins.left = 1.0;
  margins.right = 1.0;
  margins.top = 0.5;
  margins.bottom = 0.5;
  margins.header = 0.25;
  margins.footer = 0.25;

  const PrintableArea area = compute_printable_area(setup, margins, ExcelHost::kWin365);
  EXPECT_EQ(area.width_pt, 612.0 - 144.0);  // 2in horizontal.
  // 1in vertical. A 0.25in band plus its 14 pt strip (32 pt) exceeds the
  // 0.5in (36 pt)? No -- 32 < 36, so neither band reaches past its margin.
  EXPECT_EQ(area.height_pt, 792.0 - 72.0);
}

TEST(PageSetupTest, HeaderReachingPastItsMarginTakesBodyHeight) {
  // The only shape that costs body height: a header margin large enough
  // that the band plus its one-line text strip runs past the top margin.
  PageSetup setup;
  setup.paper_size = 1;  // Letter, 612 x 792 pt.
  setup.orientation = Orientation::kPortrait;
  PageMargins margins;
  margins.top = 0.5;     // 36 pt
  margins.bottom = 0.5;  // 36 pt
  margins.header = 0.5;  // 36 pt + 14 pt strip = 50 pt, i.e. 14 pt past the margin
  margins.footer = 0.0;  // collapsed entirely

  const PrintableArea area = compute_printable_area(setup, margins, ExcelHost::kWin365);
  EXPECT_EQ(area.height_pt, 792.0 - 72.0 - 14.0);
}

TEST(PageSetupTest, MacHeaderPastItsMarginTakesNoBodyHeight) {
  PageSetup setup;
  setup.paper_size = 1;  // Letter, 612 x 792 pt.
  setup.orientation = Orientation::kPortrait;
  PageMargins margins;
  margins.top = 0.5;
  margins.bottom = 0.5;
  margins.header = 0.5;
  margins.footer = 0.5;

  const PrintableArea area = compute_printable_area(setup, margins, ExcelHost::kMac365);
  EXPECT_EQ(area.height_pt, 792.0 - 72.0);
}

TEST(PageSetupTest, OversizedMarginsClampBodyToZero) {
  PageSetup setup;
  setup.paper_size = 70;  // A6: small page.
  setup.orientation = Orientation::kPortrait;
  PageMargins margins;
  margins.left = 100.0;
  margins.right = 100.0;
  margins.top = 100.0;
  margins.bottom = 100.0;

  const PrintableArea area = compute_printable_area(setup, margins, ExcelHost::kWin365);
  EXPECT_EQ(area.width_pt, 0.0);
  EXPECT_EQ(area.height_pt, 0.0);
}

}  // namespace
}  // namespace print
}  // namespace formulon
