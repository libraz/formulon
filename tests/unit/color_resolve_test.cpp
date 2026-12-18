#include "color_resolve.h"

#include <cstdint>
#include <cstdio>
#include <limits>
#include <string>

#include "gtest/gtest.h"
#include "theme.h"
#include "workbook.h"

namespace formulon {
namespace {

// Theme colour scheme the table is expressed against (clrScheme order).
constexpr std::uint32_t kExcelScheme[12] = {0xFF000000U, 0xFFFFFFFFU, 0xFF44546AU, 0xFFE7E6E6U,
                                            0xFF4472C4U, 0xFFED7D31U, 0xFFA5A5A5U, 0xFFFFC000U,
                                            0xFF5B9BD5U, 0xFF70AD47U, 0xFF0563C1U, 0xFF954F72U};

// Columns of kTintTable.
constexpr double kTints[9] = {-0.5, -0.25, -0.1, 0.0, 0.1, 0.25, 0.4, 0.6, 0.8};

// Resolved RGB by `theme` attribute index (0=lt1, 1=dk1, 2=lt2, 3=dk2, 4..11) and tint.
constexpr const char* kTintTable[12][9] = {
    {"808080", "BFBFBF", "E6E6E6", "FFFFFF", "FFFFFF", "FFFFFF", "FFFFFF", "FFFFFF", "FFFFFF"},
    {"000000", "000000", "000000", "000000", "1A1A1A", "404040", "666666", "999999", "CCCCCC"},
    {"757171", "AEAAAA", "D0CECE", "E7E6E6", "E9E9E9", "ECECEC", "F0F0F0", "F4F4F4", "FAFAFA"},
    {"222B35", "333F4F", "3D4B5F", "44546A", "51647D", "657C9C", "8497B0", "ACB9CA", "D6DCE4"},
    {"203764", "305496", "3864B4", "4472C4", "557ECA", "7395D2", "8EA9DB", "B4C6E7", "D9E1F2"},
    {"833C0C", "C65911", "EB6B16", "ED7D31", "EF8945", "F19D65", "F4B084", "F8CBAD", "FCE4D6"},
    {"525252", "7B7B7B", "949494", "A5A5A5", "ADADAD", "BBBBBB", "C9C9C9", "DBDBDB", "EDEDED"},
    {"806000", "BF8F00", "E6AC00", "FFC000", "FFC61A", "FFCF40", "FFD966", "FFE699", "FFF2CC"},
    {"1F4E78", "2F75B5", "428BCE", "5B9BD5", "6AA5D9", "84B4DF", "9BC2E6", "BDD7EE", "DDEBF7"},
    {"375623", "548235", "649B40", "70AD47", "7DB955", "93C572", "A9D08E", "C6E0B4", "E2EFDA"},
    {"023160", "03498F", "0458AC", "0563C1", "0572DE", "1A89F9", "46A0FB", "85C0FC", "C1DFFD"},
    {"492738", "703A55", "864666", "954F72", "A75880", "B67495", "C58FAA", "D8B4C6", "EBDAE2"},
};

// Indexed colour by palette index: fill foreground and font colour.
constexpr const char* kIndexedFill[66] = {
    "000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF", "000000", "FFFFFF", "FF0000",
    "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF", "800000", "008000", "000080", "808000", "800080", "008080",
    "C0C0C0", "808080", "9999FF", "993366", "FFFFCC", "CCFFFF", "660066", "FF8080", "0066CC", "CCCCFF", "000080",
    "FF00FF", "FFFF00", "00FFFF", "800080", "800000", "008080", "0000FF", "00CCFF", "CCFFFF", "CCFFCC", "FFFF99",
    "99CCFF", "FF99CC", "CC99FF", "FFCC99", "3366FF", "33CCCC", "99CC00", "FFCC00", "FF9900", "FF6600", "666699",
    "969696", "003366", "339966", "003300", "333300", "993300", "993366", "333399", "333333", "FFFFFF", "FFFFFF",
};
constexpr const char* kIndexedFont[66] = {
    "000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF", "000000", "FFFFFF", "FF0000",
    "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF", "800000", "008000", "000080", "808000", "800080", "008080",
    "C0C0C0", "808080", "9999FF", "993366", "FFFFCC", "CCFFFF", "660066", "FF8080", "0066CC", "CCCCFF", "000080",
    "FF00FF", "FFFF00", "00FFFF", "800080", "800000", "008080", "0000FF", "00CCFF", "CCFFFF", "CCFFCC", "FFFF99",
    "99CCFF", "FF99CC", "CC99FF", "FFCC99", "3366FF", "33CCCC", "99CC00", "FFCC00", "FF9900", "FF6600", "666699",
    "969696", "003366", "339966", "003300", "333300", "993300", "993366", "333399", "333333", "000000", "FFFFFF",
};

std::string Hex(std::uint32_t argb) {
  char buf[12];
  std::snprintf(buf, sizeof(buf), "%06X", argb & 0xFFFFFFU);
  return buf;
}

Theme ExcelTheme() {
  Theme theme = default_theme();
  for (std::size_t i = 0; i < kThemeColorCount; ++i) {
    theme.colors[i] = kExcelScheme[i];
  }
  return theme;
}

ColorSpec ThemeSpec(std::uint32_t index, double tint) {
  ColorSpec spec;
  spec.kind = ColorSpec::Kind::kTheme;
  spec.theme = index;
  spec.tint = tint;
  return spec;
}

ColorSpec IndexedSpec(std::uint32_t index) {
  ColorSpec spec;
  spec.kind = ColorSpec::Kind::kIndexed;
  spec.indexed = index;
  return spec;
}

TEST(ColorResolve, ProbeTable) {
  const Theme theme = ExcelTheme();
  const IndexedPalette palette;
  int theme_checked = 0;
  for (std::uint32_t index = 0; index < 12U; ++index) {
    for (int t = 0; t < 9; ++t) {
      const ResolvedColor got = resolve_color(ThemeSpec(index, quantize_tint(kTints[t])), theme, ThemeSource::kPart,
                                              palette, ColorContext::kFillForeground);
      EXPECT_EQ(Hex(got.argb), kTintTable[index][t]) << "theme=" << index << " tint=" << kTints[t];
      EXPECT_EQ(got.argb >> 24U, 0xFFU);
      EXPECT_EQ(got.resolution, ColorResolution::kExact);
      ++theme_checked;
    }
  }
  EXPECT_EQ(theme_checked, 108);
  for (std::uint32_t index = 0; index < 66U; ++index) {
    const ResolvedColor fill =
        resolve_color(IndexedSpec(index), theme, ThemeSource::kPart, palette, ColorContext::kFillForeground);
    const ResolvedColor font =
        resolve_color(IndexedSpec(index), theme, ThemeSource::kPart, palette, ColorContext::kFont);
    EXPECT_EQ(Hex(fill.argb), kIndexedFill[index]) << "indexed fill " << index;
    EXPECT_EQ(Hex(font.argb), kIndexedFont[index]) << "indexed font " << index;
  }
}

TEST(ColorResolve, ExtremeTintIsBoundedBeforeLuminanceArithmetic) {
  constexpr std::uint32_t rgb = 0xFF4472C4U;
  for (double tint : {1e300, std::numeric_limits<double>::max(), std::numeric_limits<double>::infinity()}) {
    EXPECT_EQ(apply_tint(rgb, tint), apply_tint(rgb, 1.0));
    EXPECT_EQ(apply_tint(rgb, -tint), apply_tint(rgb, -1.0));
  }
  EXPECT_EQ(apply_tint(rgb, std::numeric_limits<double>::quiet_NaN()), rgb);
  const Theme theme = ExcelTheme();
  EXPECT_EQ(resolve_color(ThemeSpec(4U, 1e300), theme, ThemeSource::kPart, {}, ColorContext::kFont).argb, 0xFFFFFFFFU);
  EXPECT_EQ(resolve_color(ThemeSpec(4U, -1e300), theme, ThemeSource::kPart, {}, ColorContext::kFont).argb, 0xFF000000U);
}

TEST(ColorResolve, ThemeFontColourWithoutTint) {
  const Theme theme = ExcelTheme();
  const char* expected[4] = {"FFFFFF", "000000", "E7E6E6", "44546A"};
  for (std::uint32_t index = 0; index < 4U; ++index) {
    EXPECT_EQ(Hex(resolve_color(ThemeSpec(index, 0.0), theme, ThemeSource::kPart, {}, ColorContext::kFont).argb),
              expected[index]);
  }
}

TEST(ColorResolve, ResolutionReflectsThemeSource) {
  const Theme theme = default_theme();
  EXPECT_EQ(resolve_color(ThemeSpec(4, 0.0), theme, ThemeSource::kPart, {}, ColorContext::kFont).resolution,
            ColorResolution::kExact);
  EXPECT_EQ(resolve_color(ThemeSpec(4, 0.0), theme, ThemeSource::kDefault, {}, ColorContext::kFont).resolution,
            ColorResolution::kDefaultTheme);
  EXPECT_EQ(resolve_color(ThemeSpec(4, 0.0), theme, ThemeSource::kUnparseable, {}, ColorContext::kFont).resolution,
            ColorResolution::kThemeUnparseable);
  EXPECT_EQ(resolve_color(ThemeSpec(12, 0.0), theme, ThemeSource::kPart, {}, ColorContext::kFont).resolution,
            ColorResolution::kIndexOutOfRange);
}

TEST(ColorResolve, IndexedBeyondPaletteIsOutOfRange) {
  const ResolvedColor got =
      resolve_color(IndexedSpec(66), default_theme(), ThemeSource::kPart, {}, ColorContext::kFont);
  EXPECT_EQ(got.resolution, ColorResolution::kIndexOutOfRange);
  EXPECT_EQ(got.argb, 0xFF000000U);
}

TEST(ColorResolve, SystemIndexesAndAutoFollowContext) {
  const Theme theme = default_theme();
  ColorSpec auto_spec;
  auto_spec.kind = ColorSpec::Kind::kAuto;
  for (const ColorSpec& spec : {IndexedSpec(64), auto_spec, ColorSpec{}}) {
    const ResolvedColor font = resolve_color(spec, theme, ThemeSource::kPart, {}, ColorContext::kFont);
    const ResolvedColor border = resolve_color(spec, theme, ThemeSource::kPart, {}, ColorContext::kBorder);
    const ResolvedColor fill = resolve_color(spec, theme, ThemeSource::kPart, {}, ColorContext::kFillBackground);
    EXPECT_EQ(font.argb, 0xFF000000U);
    EXPECT_EQ(border.argb, 0xFF000000U);
    EXPECT_EQ(fill.argb, 0xFFFFFFFFU);
    EXPECT_EQ(font.resolution, ColorResolution::kAutoContext);
  }
}

// Excel's drawn colours: a tint lightens or darkens a literal, palette or system-background colour; the system
// foreground and an automatic colour ignore it (a darkened automatic fill stays white).
TEST(ColorResolve, TintAppliesToLiteralPaletteAndSystemBackground) {
  const Theme theme = default_theme();
  const auto drawn = [&theme](ColorSpec spec, double tint, ColorContext context, const IndexedPalette& palette = {}) {
    spec.tint = quantize_tint(tint);
    return resolve_color(spec, theme, ThemeSource::kPart, palette, context).argb;
  };
  ColorSpec red;
  red.kind = ColorSpec::Kind::kRgb;
  red.rgb = 0xFFFF0000U;
  ColorSpec blue = red;
  blue.rgb = 0xFF4472C4U;
  ColorSpec automatic;
  automatic.kind = ColorSpec::Kind::kAuto;
  EXPECT_EQ(drawn(red, -0.5, ColorContext::kFont), 0xFF800000U);
  EXPECT_EQ(drawn(red, 0.4, ColorContext::kFont), 0xFFFF6666U);
  EXPECT_EQ(drawn(blue, 0.6, ColorContext::kFillForeground), 0xFFB4C6E7U);
  EXPECT_EQ(drawn(IndexedSpec(10), -0.5, ColorContext::kFont), 0xFF800000U);
  EXPECT_EQ(drawn(IndexedSpec(65), -0.5, ColorContext::kFont), 0xFF808080U);
  EXPECT_EQ(drawn(IndexedSpec(65), -0.5, ColorContext::kFillForeground), 0xFF808080U);
  EXPECT_EQ(drawn(IndexedSpec(64), -0.5, ColorContext::kFillForeground), 0xFFFFFFFFU);
  EXPECT_EQ(drawn(automatic, -0.5, ColorContext::kFillForeground), 0xFFFFFFFFU);
}

struct StoredTintRow {
  std::uint32_t base;
  int stored;  // tint * kTintScale as the file holds it
  std::uint32_t drawn;
};

// Mac Excel 365 16.118 ja-JP: a literal fill drawn at stored tints on either side of each tenth, quarter and fifth.
constexpr StoredTintRow kStoredTintRows[] = {
    {0x000000U, -32767, 0x000000U}, {0x000000U, -32766, 0x000000U}, {0x000000U, -26214, 0x000000U},
    {0x000000U, -26213, 0x000000U}, {0x000000U, -19661, 0x000000U}, {0x000000U, -19660, 0x000000U},
    {0x000000U, -16384, 0x000000U}, {0x000000U, -16383, 0x000000U}, {0x000000U, -13107, 0x000000U},
    {0x000000U, -13106, 0x000000U}, {0x000000U, -8192, 0x000000U},  {0x000000U, -8191, 0x000000U},
    {0x000000U, -6554, 0x000000U},  {0x000000U, -6553, 0x000000U},  {0x000000U, -3277, 0x000000U},
    {0x000000U, -3276, 0x000000U},  {0x000000U, -2, 0x000000U},     {0x000000U, -1, 0x000000U},
    {0x000000U, 1, 0x010101U},      {0x000000U, 2, 0x010101U},      {0x000000U, 3276, 0x1A1A1AU},
    {0x000000U, 3277, 0x1B1B1BU},   {0x000000U, 6553, 0x333333U},   {0x000000U, 6554, 0x343434U},
    {0x000000U, 8191, 0x404040U},   {0x000000U, 8192, 0x414141U},   {0x000000U, 13106, 0x666666U},
    {0x000000U, 13107, 0x676767U},  {0x000000U, 16383, 0x808080U},  {0x000000U, 16384, 0x818181U},
    {0x000000U, 19660, 0x999999U},  {0x000000U, 19661, 0x9A9A9AU},  {0x000000U, 26213, 0xCCCCCCU},
    {0x000000U, 26214, 0xCDCDCDU},  {0x000000U, 32766, 0xFFFFFFU},  {0x000000U, 32767, 0xFFFFFFU},
    {0x010101U, -32767, 0x000000U}, {0x010101U, -32766, 0x000000U}, {0x010101U, -26214, 0x000000U},
    {0x010101U, -26213, 0x000000U}, {0x010101U, -19661, 0x000000U}, {0x010101U, -19660, 0x000000U},
    {0x010101U, -16384, 0x000000U}, {0x010101U, -16383, 0x000000U}, {0x010101U, -13107, 0x000000U},
    {0x010101U, -13106, 0x000000U}, {0x010101U, -8192, 0x000000U},  {0x010101U, -8191, 0x000000U},
    {0x010101U, -6554, 0x000000U},  {0x010101U, -6553, 0x000000U},  {0x010101U, -3277, 0x000000U},
    {0x010101U, -3276, 0x000000U},  {0x010101U, -2, 0x000000U},     {0x010101U, -1, 0x000000U},
    {0x010101U, 1, 0x010101U},      {0x010101U, 2, 0x010101U},      {0x010101U, 3276, 0x1A1A1AU},
    {0x010101U, 3277, 0x1B1B1BU},   {0x010101U, 6553, 0x333333U},   {0x010101U, 6554, 0x343434U},
    {0x010101U, 8191, 0x404040U},   {0x010101U, 8192, 0x414141U},   {0x010101U, 13106, 0x666666U},
    {0x010101U, 13107, 0x676767U},  {0x010101U, 16383, 0x808080U},  {0x010101U, 16384, 0x818181U},
    {0x010101U, 19660, 0x999999U},  {0x010101U, 19661, 0x9A9A9AU},  {0x010101U, 26213, 0xCCCCCCU},
    {0x010101U, 26214, 0xCDCDCDU},  {0x010101U, 32766, 0xFFFFFFU},  {0x010101U, 32767, 0xFFFFFFU},
    {0x808080U, -32767, 0x000000U}, {0x808080U, -32766, 0x000000U}, {0x808080U, -26214, 0x181818U},
    {0x808080U, -26213, 0x1A1A1AU}, {0x808080U, -19661, 0x323232U}, {0x808080U, -19660, 0x333333U},
    {0x808080U, -16384, 0x3F3F3FU}, {0x808080U, -16383, 0x404040U}, {0x808080U, -13107, 0x4B4B4BU},
    {0x808080U, -13106, 0x4D4D4DU}, {0x808080U, -8192, 0x5F5F5FU},  {0x808080U, -8191, 0x606060U},
    {0x808080U, -6554, 0x656565U},  {0x808080U, -6553, 0x666666U},  {0x808080U, -3277, 0x727272U},
    {0x808080U, -3276, 0x737373U},  {0x808080U, -2, 0x7E7E7EU},     {0x808080U, -1, 0x7E7E7EU},
    {0x808080U, 1, 0x808080U},      {0x808080U, 2, 0x808080U},      {0x808080U, 3276, 0x8C8C8CU},
    {0x808080U, 3277, 0x8C8C8CU},   {0x808080U, 6553, 0x999999U},   {0x808080U, 6554, 0x999999U},
    {0x808080U, 8191, 0x9F9F9FU},   {0x808080U, 8192, 0x9F9F9FU},   {0x808080U, 13106, 0xB3B3B3U},
    {0x808080U, 13107, 0xB3B3B3U},  {0x808080U, 16383, 0xBFBFBFU},  {0x808080U, 16384, 0xBFBFBFU},
    {0x808080U, 19660, 0xCCCCCCU},  {0x808080U, 19661, 0xCCCCCCU},  {0x808080U, 26213, 0xE6E6E6U},
    {0x808080U, 26214, 0xE6E6E6U},  {0x808080U, 32766, 0xFFFFFFU},  {0x808080U, 32767, 0xFFFFFFU},
    {0xFDFDFDU, -32767, 0x000000U}, {0xFDFDFDU, -32766, 0x000000U}, {0xFDFDFDU, -26214, 0x323232U},
    {0xFDFDFDU, -26213, 0x323232U}, {0xFDFDFDU, -19661, 0x656565U}, {0xFDFDFDU, -19660, 0x656565U},
    {0xFDFDFDU, -16384, 0x7D7D7DU}, {0xFDFDFDU, -16383, 0x7E7E7EU}, {0xFDFDFDU, -13107, 0x979797U},
    {0xFDFDFDU, -13106, 0x979797U}, {0xFDFDFDU, -8192, 0xBDBDBDU},  {0xFDFDFDU, -8191, 0xBDBDBDU},
    {0xFDFDFDU, -6554, 0xCACACAU},  {0xFDFDFDU, -6553, 0xCACACAU},  {0xFDFDFDU, -3277, 0xE3E3E3U},
    {0xFDFDFDU, -3276, 0xE3E3E3U},  {0xFDFDFDU, -2, 0xFCFCFCU},     {0xFDFDFDU, -1, 0xFCFCFCU},
    {0xFDFDFDU, 1, 0xFDFDFDU},      {0xFDFDFDU, 2, 0xFDFDFDU},      {0xFDFDFDU, 3276, 0xFDFDFDU},
    {0xFDFDFDU, 3277, 0xFEFEFEU},   {0xFDFDFDU, 6553, 0xFDFDFDU},   {0xFDFDFDU, 6554, 0xFEFEFEU},
    {0xFDFDFDU, 8191, 0xFDFDFDU},   {0xFDFDFDU, 8192, 0xFEFEFEU},   {0xFDFDFDU, 13106, 0xFDFDFDU},
    {0xFDFDFDU, 13107, 0xFEFEFEU},  {0xFDFDFDU, 16383, 0xFEFEFEU},  {0xFDFDFDU, 16384, 0xFEFEFEU},
    {0xFDFDFDU, 19660, 0xFEFEFEU},  {0xFDFDFDU, 19661, 0xFFFFFFU},  {0xFDFDFDU, 26213, 0xFEFEFEU},
    {0xFDFDFDU, 26214, 0xFFFFFFU},  {0xFDFDFDU, 32766, 0xFFFFFFU},  {0xFDFDFDU, 32767, 0xFFFFFFU},
    {0xFEFEFEU, -32767, 0x000000U}, {0xFEFEFEU, -32766, 0x000000U}, {0xFEFEFEU, -26214, 0x323232U},
    {0xFEFEFEU, -26213, 0x323232U}, {0xFEFEFEU, -19661, 0x656565U}, {0xFEFEFEU, -19660, 0x656565U},
    {0xFEFEFEU, -16384, 0x7E7E7EU}, {0xFEFEFEU, -16383, 0x7E7E7EU}, {0xFEFEFEU, -13107, 0x989898U},
    {0xFEFEFEU, -13106, 0x989898U}, {0xFEFEFEU, -8192, 0xBEBEBEU},  {0xFEFEFEU, -8191, 0xBEBEBEU},
    {0xFEFEFEU, -6554, 0xCBCBCBU},  {0xFEFEFEU, -6553, 0xCBCBCBU},  {0xFEFEFEU, -3277, 0xE4E4E4U},
    {0xFEFEFEU, -3276, 0xE4E4E4U},  {0xFEFEFEU, -2, 0xFDFDFDU},     {0xFEFEFEU, -1, 0xFDFDFDU},
    {0xFEFEFEU, 1, 0xFEFEFEU},      {0xFEFEFEU, 2, 0xFEFEFEU},      {0xFEFEFEU, 3276, 0xFEFEFEU},
    {0xFEFEFEU, 3277, 0xFFFFFFU},   {0xFEFEFEU, 6553, 0xFEFEFEU},   {0xFEFEFEU, 6554, 0xFFFFFFU},
    {0xFEFEFEU, 8191, 0xFEFEFEU},   {0xFEFEFEU, 8192, 0xFFFFFFU},   {0xFEFEFEU, 13106, 0xFEFEFEU},
    {0xFEFEFEU, 13107, 0xFFFFFFU},  {0xFEFEFEU, 16383, 0xFEFEFEU},  {0xFEFEFEU, 16384, 0xFFFFFFU},
    {0xFEFEFEU, 19660, 0xFEFEFEU},  {0xFEFEFEU, 19661, 0xFFFFFFU},  {0xFEFEFEU, 26213, 0xFEFEFEU},
    {0xFEFEFEU, 26214, 0xFFFFFFU},  {0xFEFEFEU, 32766, 0xFFFFFFU},  {0xFEFEFEU, 32767, 0xFFFFFFU},
    {0xFF0000U, -32767, 0x000000U}, {0xFF0000U, -32766, 0x000000U}, {0xFF0000U, -26214, 0x310000U},
    {0xFF0000U, -26213, 0x330000U}, {0xFF0000U, -19661, 0x640000U}, {0xFF0000U, -19660, 0x660000U},
    {0xFF0000U, -16384, 0x7D0000U}, {0xFF0000U, -16383, 0x800000U}, {0xFF0000U, -13107, 0x970000U},
    {0xFF0000U, -13106, 0x990000U}, {0xFF0000U, -8192, 0xBD0000U},  {0xFF0000U, -8191, 0xBF0000U},
    {0xFF0000U, -6554, 0xCA0000U},  {0xFF0000U, -6553, 0xCC0000U},  {0xFF0000U, -3277, 0xE30000U},
    {0xFF0000U, -3276, 0xE60000U},  {0xFF0000U, -2, 0xFD0000U},     {0xFF0000U, -1, 0xFD0000U},
    {0xFF0000U, 1, 0xFF0000U},      {0xFF0000U, 2, 0xFF0000U},      {0xFF0000U, 3276, 0xFF1A1AU},
    {0xFF0000U, 3277, 0xFF1A1AU},   {0xFF0000U, 6553, 0xFF3333U},   {0xFF0000U, 6554, 0xFF3333U},
    {0xFF0000U, 8191, 0xFF4040U},   {0xFF0000U, 8192, 0xFF4040U},   {0xFF0000U, 13106, 0xFF6666U},
    {0xFF0000U, 13107, 0xFF6666U},  {0xFF0000U, 16383, 0xFF8080U},  {0xFF0000U, 16384, 0xFF8080U},
    {0xFF0000U, 19660, 0xFF9999U},  {0xFF0000U, 19661, 0xFF9999U},  {0xFF0000U, 26213, 0xFFCCCCU},
    {0xFF0000U, 26214, 0xFFCCCCU},  {0xFF0000U, 32766, 0xFFFFFFU},  {0xFF0000U, 32767, 0xFFFFFFU},
    {0x4472C4U, -32767, 0x000000U}, {0x4472C4U, -32766, 0x000000U}, {0x4472C4U, -26214, 0x0C1527U},
    {0x4472C4U, -26213, 0x0C1527U}, {0x4472C4U, -19661, 0x182C50U}, {0x4472C4U, -19660, 0x182C50U},
    {0x4472C4U, -16384, 0x1F3663U}, {0x4472C4U, -16383, 0x203764U}, {0x4472C4U, -13107, 0x254278U},
    {0x4472C4U, -13106, 0x254278U}, {0x4472C4U, -8192, 0x2F5395U},  {0x4472C4U, -8191, 0x305496U},
    {0x4472C4U, -6554, 0x3258A0U},  {0x4472C4U, -6553, 0x3258A0U},  {0x4472C4U, -3277, 0x3864B4U},
    {0x4472C4U, -3276, 0x3864B4U},  {0x4472C4U, -2, 0x4270C4U},     {0x4472C4U, -1, 0x4270C4U},
    {0x4472C4U, 1, 0x4471C4U},      {0x4472C4U, 2, 0x4471C4U},      {0x4472C4U, 3276, 0x557ECAU},
    {0x4472C4U, 3277, 0x5780CAU},   {0x4472C4U, 6553, 0x698DCFU},   {0x4472C4U, 6554, 0x6A8ED0U},
    {0x4472C4U, 8191, 0x7395D2U},   {0x4472C4U, 8192, 0x7395D2U},   {0x4472C4U, 13106, 0x8EA9DBU},
    {0x4472C4U, 13107, 0x8FAADCU},  {0x4472C4U, 16383, 0xA2B8E1U},  {0x4472C4U, 16384, 0xA2B8E1U},
    {0x4472C4U, 19660, 0xB4C6E7U},  {0x4472C4U, 19661, 0xB5C7E8U},  {0x4472C4U, 26213, 0xD9E1F2U},
    {0x4472C4U, 26214, 0xDAE2F3U},  {0x4472C4U, 32766, 0xFFFFFFU},  {0x4472C4U, 32767, 0xFFFFFFU},
    {0xED7D31U, -32767, 0x000000U}, {0xED7D31U, -32766, 0x000000U}, {0xED7D31U, -26214, 0x331704U},
    {0xED7D31U, -26213, 0x351704U}, {0xED7D31U, -19661, 0x672F0AU}, {0xED7D31U, -19660, 0x69300AU},
    {0xED7D31U, -16384, 0x833C0CU}, {0xED7D31U, -16383, 0x833C0CU}, {0xED7D31U, -13107, 0x9C470EU},
    {0xED7D31U, -13106, 0x9E470EU}, {0xED7D31U, -8192, 0xC65911U},  {0xED7D31U, -8191, 0xC65911U},
    {0xED7D31U, -6554, 0xD15F12U},  {0xED7D31U, -6553, 0xD26013U},  {0xED7D31U, -3277, 0xEB6B16U},
    {0xED7D31U, -3276, 0xEB6B16U},  {0xED7D31U, -2, 0xED7B30U},     {0xED7D31U, -1, 0xED7B30U},
    {0xED7D31U, 1, 0xED7C32U},      {0xED7D31U, 2, 0xED7C32U},      {0xED7D31U, 3276, 0xEF8945U},
    {0xED7D31U, 3277, 0xEF8A47U},   {0xED7D31U, 6553, 0xF0975BU},   {0xED7D31U, 6554, 0xF0975BU},
    {0xED7D31U, 8191, 0xF19D65U},   {0xED7D31U, 8192, 0xF19E67U},   {0xED7D31U, 13106, 0xF4B084U},
    {0xED7D31U, 13107, 0xF4B084U},  {0xED7D31U, 16383, 0xF5BD98U},  {0xED7D31U, 16384, 0xF7BE99U},
    {0xED7D31U, 19660, 0xF8CBADU},  {0xED7D31U, 19661, 0xF8CBADU},  {0xED7D31U, 26213, 0xFCE4D6U},
    {0xED7D31U, 26214, 0xFCE4D6U},  {0xED7D31U, 32766, 0xFFFFFFU},  {0xED7D31U, 32767, 0xFFFFFFU},
};

TEST(ColorResolve, StoredTintDrawsAsExcelDoes) {
  const Theme theme = default_theme();
  for (const StoredTintRow& row : kStoredTintRows) {
    ColorSpec spec;
    spec.kind = ColorSpec::Kind::kRgb;
    spec.rgb = 0xFF000000U | row.base;
    spec.tint = row.stored / kTintScale;
    const std::uint32_t got = resolve_color(spec, theme, ThemeSource::kPart, {}, ColorContext::kFillForeground).argb;
    EXPECT_EQ(Hex(got), Hex(row.drawn)) << Hex(row.base) << " at " << row.stored;
  }
}

TEST(ColorResolve, PaletteOverrideReplacesLeadingEntries) {
  const IndexedPalette palette = {0xFF112233U, 0x00445566U};
  const Theme theme = default_theme();
  EXPECT_EQ(resolve_color(IndexedSpec(0), theme, ThemeSource::kPart, palette, ColorContext::kFont).argb, 0xFF112233U);
  EXPECT_EQ(resolve_color(IndexedSpec(1), theme, ThemeSource::kPart, palette, ColorContext::kFont).argb, 0xFF445566U);
  EXPECT_EQ(resolve_color(IndexedSpec(2), theme, ThemeSource::kPart, palette, ColorContext::kFont).argb, 0xFFFF0000U);
}

TEST(ColorResolve, LiteralRgbIsExact) {
  ColorSpec spec;
  spec.kind = ColorSpec::Kind::kRgb;
  spec.rgb = 0xFF123456U;
  const ResolvedColor got = resolve_color(spec, default_theme(), ThemeSource::kDefault, {}, ColorContext::kFont);
  EXPECT_EQ(got.argb, 0xFF123456U);
  EXPECT_EQ(got.resolution, ColorResolution::kExact);
}

TEST(ColorResolve, WorkbookOverloadUsesWorkbookTheme) {
  Workbook wb = Workbook::create();
  EXPECT_EQ(resolve_color(wb, ThemeSpec(4, 0.0), ColorContext::kFont).resolution, ColorResolution::kDefaultTheme);
  ThemeColors colors = default_theme().colors;
  colors[4] = 0xFF010203U;
  ASSERT_TRUE(static_cast<bool>(wb.set_theme_colors(colors)));
  const ResolvedColor got = resolve_color(wb, ThemeSpec(4, 0.0), ColorContext::kFont);
  EXPECT_EQ(got.argb, 0xFF010203U);
  EXPECT_EQ(got.resolution, ColorResolution::kExact);
}

}  // namespace
}  // namespace formulon
