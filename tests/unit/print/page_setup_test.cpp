//
// Unit tests for the print paper-geometry layer (`src/print/page_setup`).

#include "print/page_setup.h"

#include "gtest/gtest.h"
#include "sheet.h"

namespace formulon {
namespace print {
namespace {

// Paper sizes in points are mm * 72 / 25.4, written out to every digit.

TEST(PageSetupTest, A4PortraitDimensions) {
  const PaperDimensions a4 = resolve_paper_dimensions(/*A4=*/9);
  EXPECT_EQ(a4.width_pt, 595.27559055118115);
  EXPECT_EQ(a4.height_pt, 841.88976377952758);
}

TEST(PageSetupTest, LetterDimensions) {
  const PaperDimensions letter = resolve_paper_dimensions(/*Letter=*/1);
  EXPECT_EQ(letter.width_pt, 612.0);
  EXPECT_EQ(letter.height_pt, 792.0);
}

TEST(PageSetupTest, LegalDimensions) {
  const PaperDimensions legal = resolve_paper_dimensions(/*Legal=*/5);
  EXPECT_EQ(legal.width_pt, 612.0);
  EXPECT_EQ(legal.height_pt, 1008.0);
}

TEST(PageSetupTest, B4JisDimensions) {
  const PaperDimensions b4 = resolve_paper_dimensions(/*B4 JIS=*/12);
  EXPECT_EQ(b4.width_pt, 728.50393700787401);
  EXPECT_EQ(b4.height_pt, 1031.8110236220473);
}

TEST(PageSetupTest, B5JisDimensions) {
  const PaperDimensions b5 = resolve_paper_dimensions(/*B5 JIS=*/13);
  EXPECT_EQ(b5.width_pt, 515.90551181102364);
  EXPECT_EQ(b5.height_pt, 728.50393700787401);
}

TEST(PageSetupTest, UnknownPaperCodeFallsBackToA4) {
  const PaperDimensions unknown = resolve_paper_dimensions(/*nonexistent=*/9999);
  const PaperDimensions a4 = resolve_paper_dimensions(9);
  EXPECT_EQ(unknown.width_pt, a4.width_pt);
  EXPECT_EQ(unknown.height_pt, a4.height_pt);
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
