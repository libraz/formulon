#include "drawing/shape_effective_style.h"

#include <cstddef>
#include <cstdint>
#include <cstdio>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "chart/chart_model.h"
#include "drawing/drawing_color.h"
#include "drawing/drawing_geometry.h"
#include "drawing/drawing_xml.h"
#include "font_metrics.h"
#include "gtest/gtest.h"
#include "io/ooxml/part_dom.h"
#include "io/ooxml_reader.h"
#include "io/theme_part.h"
#include "pugixml.hpp"
#include "workbook.h"

namespace formulon {
namespace {

Workbook ReadFixture(const std::string& name) {
  const std::string path = std::string(FORMULON_FIXTURES_DIR) + "/excel/shapes/" + name;
  std::vector<std::uint8_t> bytes;
  if (FILE* file = std::fopen(path.c_str(), "rb")) {
    for (int c = std::fgetc(file); c != EOF; c = std::fgetc(file)) {
      bytes.push_back(static_cast<std::uint8_t>(c));
    }
    std::fclose(file);
  }
  auto read = io::read_ooxml(io::ByteSpan{bytes.data(), bytes.size()});
  if (!read) {
    ADD_FAILURE() << "cannot read " << path;
    return Workbook::create();
  }
  return std::move(read.value().workbook);
}

/// The resolved style of object `id` on `sheet`, or a default record after a failure is recorded.
ShapeEffectiveStyle Style(const Workbook& wb, std::size_t sheet, std::uint32_t id) {
  auto style = shape_effective_style(wb, sheet, id);
  if (!style) {
    ADD_FAILURE() << "shape_effective_style failed: " << style.error().message();
    return {};
  }
  if (!style.value()) {
    ADD_FAILURE() << "no style for object " << id << " on sheet " << sheet;
    return {};
  }
  return *style.value();
}

bool Absent(const Workbook& wb, std::size_t sheet, std::uint32_t id) {
  auto style = shape_effective_style(wb, sheet, id);
  return style && !style.value().has_value();
}

/// The rendered colour as 0xRRGGBB; 0xFFFFFFFF when there is none.
std::uint32_t Rgb(const std::optional<DrawingColor>& color) {
  return color && color->resolved_argb ? (*color->resolved_argb & 0xFFFFFFU) : 0xFFFFFFFFU;
}

/// Parses part `path` of `wb`, applies `edit` to its root element and stores it back.
template <class Edit>
void EditPart(Workbook& wb, const std::string& path, Edit&& edit) {
  pugi::xml_document doc;
  ASSERT_TRUE(static_cast<bool>(io::ooxml::load_part_dom(wb, path, "test", doc)));
  edit(doc.document_element());
  ASSERT_TRUE(static_cast<bool>(io::ooxml::store_part_dom(wb, path, doc)));
}

std::string DrawingPath(const Workbook& wb, std::size_t sheet) {
  auto path = sheet_drawing_path(wb, sheet);
  return path ? path.value() : std::string();
}

/// Appends `fragment` (one anchor) to the drawing of `sheet`.
void AppendAnchor(Workbook& wb, std::size_t sheet, const std::string& fragment) {
  EditPart(wb, DrawingPath(wb, sheet),
           [&fragment](pugi::xml_node root) { ASSERT_TRUE(root.append_buffer(fragment.data(), fragment.size())); });
}

/// A two-cell anchor holding `content`.
std::string Anchor(const std::string& content) {
  return "<xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row>"
         "<xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff>"
         "<xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>" +
         content + "<xdr:clientData/></xdr:twoCellAnchor>";
}

/// A rectangle with id `id`, the given `spPr` paint and the default rectangle's style.
std::string Rect(std::uint32_t id, const std::string& paint) {
  return "<xdr:sp macro=\"\" textlink=\"\"><xdr:nvSpPr><xdr:cNvPr id=\"" + std::to_string(id) +
         "\" name=\"R\"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom>" +
         paint +
         "</xdr:spPr><xdr:style><a:lnRef idx=\"2\"><a:schemeClr val=\"accent1\"><a:shade val=\"15000\"/>"
         "</a:schemeClr></a:lnRef><a:fillRef idx=\"1\"><a:schemeClr val=\"accent1\"/></a:fillRef>"
         "<a:effectRef idx=\"0\"><a:schemeClr val=\"accent1\"/></a:effectRef><a:fontRef idx=\"minor\">"
         "<a:schemeClr val=\"lt1\"/></a:fontRef></xdr:style></xdr:sp>";
}

/// The first element under `root` with local name `name`.
pugi::xml_node Find(const pugi::xml_node& root, std::string_view name) {
  return root.find_node([name](const pugi::xml_node& n) { return local_name(n) == name; });
}

void ExpectDefaultRectangle(const ShapeEffectiveStyle& s) {
  EXPECT_EQ(Rgb(s.fill.color), 0x156082U);
  EXPECT_FALSE(s.fill.none);
  EXPECT_FALSE(s.fill.other);
  EXPECT_EQ(Rgb(s.line.color), 0x042433U);
  EXPECT_EQ(s.line.width_emu, std::optional<std::int64_t>(19050));
  EXPECT_EQ(s.line.dash, std::optional<ChartLineDash>(ChartLineDash::kSolid));
  EXPECT_FALSE(s.line.none);
  EXPECT_EQ(s.font_scheme, kFontSchemeMinor);
  EXPECT_EQ(Rgb(s.font_color), 0xFFFFFFU);
  EXPECT_EQ(s.font_size_pt, 11.0);
}

// Sheets of style_resolution.xlsx, each holding one shape with id 2.
enum ResolutionSheet : std::size_t {
  kBg1002 = 0,
  kBg1002LumMod = 1,
  kBg1002Shade = 2,
  kFillRef2 = 3,
  kRef4 = 4,
  kRef0 = 5,
  kNoStyleRedLine = 6,
  kLnRef1 = 7,
  kLnRef3 = 8,
  kWidthOnly = 9,
  kDashOnly = 10,
  kRunNoColor = 11,
  kNoStyleRun = 12,
};

TEST(ShapeEffectiveStyle, BgFillReferenceResolvesToExcelRgb) {
  const Workbook wb = ReadFixture("style_resolution.xlsx");
  EXPECT_EQ(Rgb(Style(wb, kBg1002, 2).fill.color), 0x2A75A5U);
  EXPECT_EQ(Rgb(Style(wb, kBg1002LumMod, 2).fill.color), 0x326181U);
  EXPECT_EQ(Rgb(Style(wb, kBg1002Shade, 2).fill.color), 0x325E7EU);
  // The reference's transforms come first, the entry's after them.
  const ShapeEffectiveStyle s = Style(wb, kBg1002LumMod, 2);
  ASSERT_TRUE(s.fill.color.has_value());
  ASSERT_EQ(s.fill.color->transforms.size(), 3U);
  EXPECT_EQ(s.fill.color->transforms[0].name, "lumMod");
  EXPECT_EQ(s.fill.color->transforms[1].name, "tint");
  EXPECT_EQ(s.fill.color->transforms[2].name, "satMod");
  EXPECT_EQ(s.fill.color->base.kind, ColorSpec::Kind::kTheme);
  EXPECT_EQ(s.fill.color->base.theme, 4U);
}

TEST(ShapeEffectiveStyle, DefaultRectangleMatchesExcel) {
  const Workbook wb = ReadFixture("insert_defaults.xlsx");
  ExpectDefaultRectangle(Style(wb, 0, 2));
}

TEST(ShapeEffectiveStyle, WorkbookWithoutThemePartResolvesAgainstTheDefaultScheme) {
  const Workbook wb = ReadFixture("no_theme_part.xlsx");
  ExpectDefaultRectangle(Style(wb, 0, 2));
}

TEST(ShapeEffectiveStyle, GradientReferenceIsOther) {
  const Workbook wb = ReadFixture("style_resolution.xlsx");
  const ShapeEffectiveStyle s = Style(wb, kFillRef2, 2);
  EXPECT_TRUE(s.fill.other);
  EXPECT_FALSE(s.fill.none);
  EXPECT_FALSE(s.fill.color.has_value());
}

TEST(ShapeEffectiveStyle, IndexPastTheListTakesTheLastEntry) {
  const Workbook resolution = ReadFixture("style_resolution.xlsx");
  const ShapeEffectiveStyle e4 = Style(resolution, kRef4, 2);
  EXPECT_TRUE(e4.fill.other);
  EXPECT_EQ(Rgb(e4.line.color), 0x156082U);
  EXPECT_EQ(e4.line.width_emu, std::optional<std::int64_t>(2 * kEmuPerPoint));

  const Workbook clamp = ReadFixture("style_index_clamp.xlsx");
  EXPECT_TRUE(Style(clamp, 0, 2).fill.other);  // fillRef 999
  EXPECT_TRUE(Style(clamp, 1, 2).fill.other);  // fillRef 1004
  EXPECT_TRUE(Style(clamp, 2, 2).fill.other);  // fillRef 1003
  const ShapeEffectiveStyle ln7 = Style(clamp, 3, 2);
  EXPECT_EQ(Rgb(ln7.line.color), 0x156082U);
  EXPECT_EQ(ln7.line.width_emu, std::optional<std::int64_t>(2 * kEmuPerPoint));
  EXPECT_EQ(Rgb(ln7.fill.color), 0x156082U);
}

TEST(ShapeEffectiveStyle, IndexZeroIsNone) {
  const Workbook wb = ReadFixture("style_resolution.xlsx");
  const ShapeEffectiveStyle s = Style(wb, kRef0, 2);
  EXPECT_TRUE(s.fill.none);
  EXPECT_TRUE(s.line.none);
  EXPECT_FALSE(s.line.width_emu.has_value());
  EXPECT_FALSE(s.line.color.has_value());
}

TEST(ShapeEffectiveStyle, WidthlessLineWithoutStyleIsThreeQuarterPoint) {
  const Workbook wb = ReadFixture("style_resolution.xlsx");
  const ShapeEffectiveStyle s = Style(wb, kNoStyleRedLine, 2);
  EXPECT_EQ(Rgb(s.line.color), 0xFF0000U);
  EXPECT_EQ(s.line.width_emu, std::optional<std::int64_t>(9525));
  EXPECT_FALSE(s.line.none);
  EXPECT_TRUE(s.fill.none);
}

TEST(ShapeEffectiveStyle, LineReferenceIndexPicksTheWidth) {
  const Workbook wb = ReadFixture("style_resolution.xlsx");
  EXPECT_EQ(Style(wb, kLnRef1, 2).line.width_emu, std::optional<std::int64_t>(kEmuPerPoint));
  EXPECT_EQ(Style(wb, kLnRef3, 2).line.width_emu, std::optional<std::int64_t>(2 * kEmuPerPoint));
  EXPECT_EQ(Rgb(Style(wb, kLnRef1, 2).line.color), 0x156082U);
}

TEST(ShapeEffectiveStyle, StatedLineMembersOverrideTheStyleOneByOne) {
  const Workbook wb = ReadFixture("style_resolution.xlsx");
  const ShapeEffectiveStyle width = Style(wb, kWidthOnly, 2);
  EXPECT_EQ(width.line.width_emu, std::optional<std::int64_t>(3 * kEmuPerPoint));
  EXPECT_EQ(Rgb(width.line.color), 0x042433U);
  EXPECT_EQ(width.line.dash, std::optional<ChartLineDash>(ChartLineDash::kSolid));

  const ShapeEffectiveStyle dash = Style(wb, kDashOnly, 2);
  EXPECT_EQ(dash.line.dash, std::optional<ChartLineDash>(ChartLineDash::kDash));
  EXPECT_EQ(dash.line.dash_name, "dash");
  EXPECT_EQ(dash.line.width_emu, std::optional<std::int64_t>(19050));
  EXPECT_EQ(Rgb(dash.line.color), 0x042433U);
}

TEST(ShapeEffectiveStyle, FontFallsThroughToStyleThenBlack) {
  const Workbook wb = ReadFixture("style_resolution.xlsx");
  const ShapeEffectiveStyle run = Style(wb, kRunNoColor, 2);
  EXPECT_EQ(Rgb(run.font_color), 0xFFFFFFU);
  EXPECT_EQ(run.font_size_pt, 11.0);
  EXPECT_EQ(run.font_scheme, kFontSchemeMinor);

  const ShapeEffectiveStyle bare = Style(wb, kNoStyleRun, 2);
  EXPECT_EQ(Rgb(bare.font_color), 0x000000U);
  EXPECT_EQ(bare.font_color.base.kind, ColorSpec::Kind::kRgb);
  EXPECT_EQ(bare.font_size_pt, 11.0);
  EXPECT_EQ(bare.font_scheme, 0U);
  EXPECT_TRUE(bare.fill.none);
  EXPECT_TRUE(bare.line.none);
}

TEST(ShapeEffectiveStyle, TextBoxTakesItsStatedPaint) {
  const Workbook wb = ReadFixture("default_names_ja.xlsx");
  const ShapeEffectiveStyle s = Style(wb, 0, 5);
  EXPECT_EQ(Rgb(s.fill.color), 0xFFFFFFU);
  EXPECT_EQ(Rgb(s.line.color), 0xBCBCBCU);
  EXPECT_EQ(s.line.width_emu, std::optional<std::int64_t>(9525));
  EXPECT_FALSE(s.line.none);
  // The style's font colour is dk1.
  EXPECT_EQ(Rgb(s.font_color), 0x000000U);
  EXPECT_EQ(s.font_size_pt, 11.0);
}

TEST(ShapeEffectiveStyle, ConnectorHasALineAndNoFill) {
  const Workbook wb = ReadFixture("insert_defaults.xlsx");
  for (const std::uint32_t id : {6U, 7U}) {
    const ShapeEffectiveStyle s = Style(wb, 0, id);
    EXPECT_EQ(Rgb(s.line.color), 0x156082U) << id;
    EXPECT_EQ(s.line.width_emu, std::optional<std::int64_t>(19050)) << id;
    EXPECT_TRUE(s.fill.none) << id;
    EXPECT_EQ(Rgb(s.font_color), 0x000000U) << id;
    EXPECT_EQ(s.font_size_pt, 11.0) << id;
  }
}

TEST(ShapeEffectiveStyle, OpenPresetHasALineAndNoFill) {
  const Workbook wb = ReadFixture("insert_defaults_open.xlsx");
  for (std::uint32_t id = 3; id <= 9; ++id) {
    const ShapeEffectiveStyle s = Style(wb, 0, id);
    EXPECT_TRUE(s.fill.none) << id;
    EXPECT_EQ(Rgb(s.line.color), 0x156082U) << id;
    EXPECT_EQ(s.line.width_emu, std::optional<std::int64_t>(19050)) << id;
    EXPECT_EQ(Rgb(s.font_color), 0x000000U) << id;
  }
}

TEST(ShapeEffectiveStyle, StatedFillAndNoLineWinOverTheStyle) {
  Workbook wb = ReadFixture("insert_defaults.xlsx");
  AppendAnchor(wb, 0,
               Anchor(Rect(40, "<a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill><a:ln><a:noFill/></a:ln>")));
  const ShapeEffectiveStyle s = Style(wb, 0, 40);
  EXPECT_EQ(Rgb(s.fill.color), 0xFF0000U);
  EXPECT_FALSE(s.fill.none);
  EXPECT_TRUE(s.line.none);
  EXPECT_FALSE(s.line.width_emu.has_value());
  EXPECT_FALSE(s.line.color.has_value());
}

TEST(ShapeEffectiveStyle, GradientStatedOnTheLineKeepsTheStyleWidth) {
  Workbook wb = ReadFixture("insert_defaults.xlsx");
  AppendAnchor(wb, 0,
               Anchor(Rect(41,
                           "<a:ln><a:gradFill><a:gsLst><a:gs pos=\"0\"><a:srgbClr val=\"FF0000\"/></a:gs>"
                           "</a:gsLst></a:gradFill></a:ln>")));
  const ShapeEffectiveStyle s = Style(wb, 0, 41);
  EXPECT_TRUE(s.line.other);
  EXPECT_FALSE(s.line.color.has_value());
  EXPECT_EQ(s.line.width_emu, std::optional<std::int64_t>(19050));
}

TEST(ShapeEffectiveStyle, ShapeInsideAlternateContentReadsTheFirstChoice) {
  Workbook wb = ReadFixture("insert_defaults.xlsx");
  AppendAnchor(wb, 0,
               Anchor("<mc:AlternateContent "
                      "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\">"
                      "<mc:Choice Requires=\"a14\">" +
                      Rect(42, "<a:solidFill><a:srgbClr val=\"00FF00\"/></a:solidFill>") + "</mc:Choice><mc:Fallback>" +
                      Rect(42, "<a:solidFill><a:srgbClr val=\"0000FF\"/></a:solidFill>") +
                      "</mc:Fallback></mc:AlternateContent>"));
  EXPECT_EQ(Rgb(Style(wb, 0, 42).fill.color), 0x00FF00U);
}

TEST(ShapeEffectiveStyle, ThemeListsLongerThanThreeAreIndexedInFull) {
  Workbook wb = ReadFixture("style_resolution.xlsx");
  EditPart(wb, io::theme_part_path(wb), [](pugi::xml_node root) {
    const std::string fill = "<a:solidFill><a:srgbClr val=\"00FF00\"/></a:solidFill>";
    const std::string line = "<a:ln w=\"50800\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:ln>";
    ASSERT_TRUE(Find(root, "fillStyleLst").append_buffer(fill.data(), fill.size()));
    ASSERT_TRUE(Find(root, "lnStyleLst").append_buffer(line.data(), line.size()));
  });
  const ShapeEffectiveStyle s = Style(wb, kRef4, 2);
  EXPECT_EQ(Rgb(s.fill.color), 0x00FF00U);
  EXPECT_EQ(Rgb(s.line.color), 0x156082U);
  EXPECT_EQ(s.line.width_emu, std::optional<std::int64_t>(4 * kEmuPerPoint));
}

TEST(ShapeEffectiveStyle, EmptyThemeListsResolveToNone) {
  Workbook wb = ReadFixture("insert_defaults.xlsx");
  EditPart(wb, io::theme_part_path(wb), [](pugi::xml_node root) {
    for (const char* name : {"fillStyleLst", "lnStyleLst", "bgFillStyleLst"}) {
      pugi::xml_node list = Find(root, name);
      while (list.first_child()) {
        list.remove_child(list.first_child());
      }
    }
  });
  const ShapeEffectiveStyle s = Style(wb, 0, 2);
  EXPECT_TRUE(s.fill.none);
  EXPECT_TRUE(s.line.none);
  EXPECT_EQ(Rgb(s.font_color), 0xFFFFFFU);
}

TEST(ShapeEffectiveStyle, ThemeWithoutFormatSchemeUsesTheDefaultScheme) {
  Workbook wb = ReadFixture("insert_defaults.xlsx");
  EditPart(wb, io::theme_part_path(wb), [](pugi::xml_node root) {
    pugi::xml_node fmt = Find(root, "fmtScheme");
    fmt.parent().remove_child(fmt);
  });
  ExpectDefaultRectangle(Style(wb, 0, 2));
}

TEST(ShapeEffectiveStyle, NonShapesAndMissingIdsReadNothing) {
  Workbook wb = ReadFixture("default_names_ja.xlsx");
  EXPECT_TRUE(Absent(wb, 0, 8));    // picture
  EXPECT_TRUE(Absent(wb, 0, 9));    // chart
  EXPECT_TRUE(Absent(wb, 0, 999));  // no such object
  AppendAnchor(wb, 0,
               Anchor("<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id=\"50\" name=\"G\"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>"
                      "<xdr:grpSpPr/>" +
                      Rect(51, "") + "</xdr:grpSp>"));
  EXPECT_TRUE(Absent(wb, 0, 50));  // group
  EXPECT_TRUE(Absent(wb, 0, 51));  // shape inside a group
}

TEST(ShapeEffectiveStyle, UnparseableDrawingIsAnError) {
  Workbook wb = ReadFixture("insert_defaults.xlsx");
  EditPart(wb, DrawingPath(wb, 0), [](pugi::xml_node root) { root.set_name("notDrawing"); });
  auto style = shape_effective_style(wb, 0, 2);
  ASSERT_FALSE(static_cast<bool>(style));
  EXPECT_EQ(style.error().code, FormulonErrorCode::kIoDrawingUnparseable);
}

}  // namespace
}  // namespace formulon
