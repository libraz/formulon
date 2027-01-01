// `<sheetFormatPr>` attributes survive an xlsx save -> load round trip, and
// rows on a sheet whose rows are hidden by default keep their cells.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "excel_profile.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/writer.h"
#include "io/zip_reader.h"
#include "sheet.h"
#include "support/roundtrip_symmetry.h"
#include "workbook.h"

namespace formulon {
namespace {

TEST(SheetFormatPrRoundTrip, AllAttributesSurviveSaveAndLoad) {
  Workbook src = Workbook::create();
  SheetFormatDefaults& defaults = src.sheet(0).mutable_format_defaults();
  defaults.has_default_row_height = true;
  defaults.default_row_height = 15.75;
  defaults.has_default_col_width = true;
  defaults.default_col_width = 9.5;
  defaults.base_col_width = 10.0;
  defaults.custom_height = true;
  defaults.zero_height = true;
  defaults.thick_top = true;
  defaults.thick_bottom = true;
  // The gutter depth is derived from the levels the rows and columns carry.
  RowLayout row;
  row.row = 4;
  row.outline_level = 2;
  src.sheet(0).mutable_layout().row_overrides.push_back(row);
  ColumnLayout col;
  col.first = 1;
  col.last = 1;
  col.outline_level = 3;
  src.sheet(0).mutable_layout().columns.push_back(col);

  auto save_or = src.save();
  ASSERT_TRUE(static_cast<bool>(save_or)) << save_or.error().message();
  const std::vector<std::uint8_t>& bytes = save_or.value();

  io::ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(io::ByteSpan{bytes.data(), bytes.size()})));
  auto entry_or = zip.read_entry("xl/worksheets/sheet1.xml");
  ASSERT_TRUE(static_cast<bool>(entry_or));
  const std::string xml(reinterpret_cast<const char*>(entry_or.value().data()), entry_or.value().size());
  EXPECT_NE(xml.find("customHeight=\"1\""), std::string::npos) << xml;

  auto read_or = io::read_ooxml(io::ByteSpan{bytes.data(), bytes.size()});
  ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message();
  const SheetFormatDefaults& out = read_or.value().workbook.sheet(0).format_defaults();
  EXPECT_TRUE(out.has_default_row_height);
  EXPECT_EQ(out.default_row_height, 15.75);
  EXPECT_TRUE(out.has_default_col_width);
  EXPECT_EQ(out.default_col_width, 9.5);
  EXPECT_EQ(out.base_col_width, 10.0);
  EXPECT_TRUE(out.custom_height);
  EXPECT_TRUE(out.zero_height);
  EXPECT_TRUE(out.thick_top);
  EXPECT_TRUE(out.thick_bottom);
  EXPECT_EQ(out.outline_level_row, 2U);
  EXPECT_EQ(out.outline_level_col, 3U);
}

TEST(SheetFormatPrRoundTrip, CustomHeightAloneIsKept) {
  Workbook src = Workbook::create();
  SheetFormatDefaults& defaults = src.sheet(0).mutable_format_defaults();
  defaults.has_default_row_height = true;
  defaults.default_row_height = 15.75;
  defaults.custom_height = true;

  auto save_or = src.save();
  ASSERT_TRUE(static_cast<bool>(save_or));
  auto read_or = io::read_ooxml(io::ByteSpan{save_or.value().data(), save_or.value().size()});
  ASSERT_TRUE(static_cast<bool>(read_or));
  const SheetFormatDefaults& out = read_or.value().workbook.sheet(0).format_defaults();
  EXPECT_TRUE(out.custom_height);
  EXPECT_FALSE(out.zero_height);
  EXPECT_FALSE(out.thick_top);
  EXPECT_EQ(out.outline_level_row, 0U);
}

TEST(SheetFormatPrRoundTrip, OutlineOnlySheetWritesDefaultRowHeight) {
  Workbook src = Workbook::create();
  RowLayout row;
  row.row = 4;
  row.outline_level = 1;
  src.sheet(0).mutable_layout().row_overrides.push_back(row);
  ASSERT_FALSE(src.sheet(0).format_defaults().has_default_row_height);

  auto save_or = src.save();
  ASSERT_TRUE(static_cast<bool>(save_or)) << save_or.error().message();
  io::ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(io::ByteSpan{save_or.value().data(), save_or.value().size()})));
  auto entry_or = zip.read_entry("xl/worksheets/sheet1.xml");
  ASSERT_TRUE(static_cast<bool>(entry_or));
  const std::string xml(reinterpret_cast<const char*>(entry_or.value().data()), entry_or.value().size());
  const std::size_t at = xml.find("<sheetFormatPr");
  ASSERT_NE(at, std::string::npos) << xml;
  const std::string element = xml.substr(at, xml.find("/>", at) - at);
  EXPECT_NE(element.find("outlineLevelRow=\"1\""), std::string::npos) << element;
  EXPECT_NE(element.find("defaultRowHeight=\""), std::string::npos) << element;
}

// Columns B:D carry xf 4 (built-in number format 4) on a zeroHeight sheet; row 4
// holds B4:D4 as explicit xf-0 cells, row 5 a value.
std::vector<std::uint8_t> ZeroHeightDefaultCellsBook() {
  auto saved = Workbook::create().save();
  EXPECT_TRUE(static_cast<bool>(saved));
  if (!saved) {
    return {};
  }
  std::string styles;
  EXPECT_TRUE(test::extract_part(test::span_of(saved.value()), "xl/styles.xml", &styles));
  constexpr std::string_view kEnd = "</cellXfs>";
  const std::size_t first = styles.find("<cellXfs");
  const std::size_t last = styles.find(kEnd);
  if (first == std::string::npos || last == std::string::npos) {
    ADD_FAILURE() << styles;
    return {};
  }
  std::string xfs = "<cellXfs count=\"5\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>";
  for (int k = 1; k <= 4; ++k) {
    xfs.append("<xf numFmtId=\"")
        .append(std::to_string(k))
        .append("\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/>");
  }
  xfs.append(kEnd);
  styles.replace(first, last + kEnd.size() - first, xfs);
  const std::string sheet =
      "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><dimension ref=\"A4:D5\"/>"
      "<sheetFormatPr baseColWidth=\"10\" defaultRowHeight=\"20\" zeroHeight=\"1\"/>"
      "<cols><col min=\"2\" max=\"4\" width=\"10.83203125\" style=\"4\"/></cols><sheetData>"
      "<row r=\"4\"><c r=\"B4\" s=\"0\"/><c r=\"C4\" s=\"0\"/><c r=\"D4\" s=\"0\"/></row>"
      "<row r=\"5\"><c r=\"A5\"><v>1</v></c></row></sheetData></worksheet>";
  return test::replace_parts(test::span_of(saved.value()),
                             {{"xl/styles.xml", styles}, {"xl/worksheets/sheet1.xml", sheet}});
}

// The `<row r="4" ...>` element of `wb` saved as `.xlsx`, up to its end.
std::string SavedRow4(const Workbook& wb) {
  auto saved = io::write_ooxml(wb);
  EXPECT_TRUE(static_cast<bool>(saved));
  std::string xml;
  if (!saved || !test::extract_part(test::span_of(saved.value()), "xl/worksheets/sheet1.xml", &xml)) {
    return {};
  }
  const std::size_t at = xml.find("<row r=\"4\"");
  if (at == std::string::npos) {
    return xml;
  }
  const std::size_t tag_end = xml.find('>', at);
  if (xml[tag_end - 1U] == '/') {
    return xml.substr(at, tag_end + 1U - at);
  }
  return xml.substr(at, xml.find("</row>", at) + 6U - at);
}

void ExpectRow4KeepsItsCells(const std::string& row) {
  EXPECT_EQ(row.rfind("<row r=\"4\"", 0), 0U) << row;
  EXPECT_EQ(row.find("customFormat"), std::string::npos) << row;
  for (const char* ref : {"<c r=\"B4\"", "<c r=\"C4\"", "<c r=\"D4\""}) {
    EXPECT_NE(row.find(ref), std::string::npos) << ref << " in " << row;
  }
}

TEST(SheetFormatPrRoundTrip, ZeroHeightRowOfDefaultCellsKeepsItsCells) {
  auto loaded = io::read_ooxml(test::span_of(ZeroHeightDefaultCellsBook()));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  const Workbook& wb = loaded.value().workbook;
  ExpectRow4KeepsItsCells(SavedRow4(wb));

  auto xlsb = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(xlsb));
  auto back = io::xlsb::read_xlsb(test::span_of(xlsb.value()));
  ASSERT_TRUE(static_cast<bool>(back)) << back.error().message();
  for (const RowLayout& entry : back.value().workbook.sheet(0).layout().row_overrides) {
    EXPECT_FALSE(entry.row == 3U && entry.has_style);
  }
  ExpectRow4KeepsItsCells(SavedRow4(back.value().workbook));
}

// Mac Excel 365 ja-JP (游ゴシック 12) opens stated widths snapped to whole pixels, customWidth or not, and saves
// them so in .xlsx and .xlsb: 10.75 and 10.78515625 keep 10.7109375, 10.8203125 keeps 10.85546875.
TEST(SheetFormatPrRoundTrip, MacLoadSnapsStatedColumnWidthsToWholePixels) {
  const ExcelProfile mac{ExcelHost::kMac365, ExcelLocale::kJaJP};
  Workbook src = Workbook::create_for_profile(mac);
  const std::vector<std::pair<double, double>> widths = {
      {10.75, 10.7109375}, {10.78515625, 10.7109375}, {10.8203125, 10.85546875}, {10.85546875, 10.85546875}};
  for (std::size_t i = 0; i < widths.size(); ++i) {
    ColumnLayout col;
    col.first = col.last = static_cast<std::uint32_t>(i + 1U);
    col.width = widths[i].first;
    col.has_width = true;
    // A non-custom width equal to the sheet default is cleared on load, so only the wider one goes without customWidth.
    col.custom_width = i != 2U;
    src.sheet(0).mutable_layout().columns.push_back(col);
  }
  io::ReadOptions options;
  options.profile = mac;
  auto xlsx = io::write_ooxml(src);
  ASSERT_TRUE(static_cast<bool>(xlsx)) << xlsx.error().message();
  auto bin = io::xlsb::write_xlsb(src);
  ASSERT_TRUE(static_cast<bool>(bin)) << bin.error().message();
  auto from_xlsx = io::read_ooxml(test::span_of(xlsx.value()), options);
  ASSERT_TRUE(static_cast<bool>(from_xlsx)) << from_xlsx.error().message();
  auto from_xlsb = io::xlsb::read_xlsb(test::span_of(bin.value()), options);
  ASSERT_TRUE(static_cast<bool>(from_xlsb)) << from_xlsb.error().message();
  for (const Workbook* back : {&from_xlsx.value().workbook, &from_xlsb.value().workbook}) {
    const std::vector<ColumnLayout>& cols = back->sheet(0).layout().columns;
    for (std::size_t i = 0; i < widths.size(); ++i) {
      const auto at = std::find_if(cols.begin(), cols.end(), [&](const ColumnLayout& c) { return c.first == i + 1U; });
      ASSERT_NE(at, cols.end()) << i;
      EXPECT_EQ(at->width, widths[i].second) << widths[i].first;
    }
  }
}

// A book from Mac en-US (Aptos Narrow 12) opened under ja-JP lays its widths out on the ja-JP Normal font, as Mac
// Excel ja-JP saves 10.83203125 as 10.85546875.
TEST(SheetFormatPrRoundTrip, MacLoadSnapsOnTheOpeningProfilesFont) {
  Workbook src = Workbook::create_for_profile(ExcelProfile{ExcelHost::kMac365, ExcelLocale::kEnUS});
  ColumnLayout col;
  col.first = col.last = 1U;
  col.width = 10.83203125;
  col.has_width = true;
  col.custom_width = true;
  src.sheet(0).mutable_layout().columns.push_back(col);
  io::ReadOptions options;
  options.profile = ExcelProfile{ExcelHost::kMac365, ExcelLocale::kJaJP};
  auto xlsx = io::write_ooxml(src);
  ASSERT_TRUE(static_cast<bool>(xlsx)) << xlsx.error().message();
  auto back = io::read_ooxml(test::span_of(xlsx.value()), options);
  ASSERT_TRUE(static_cast<bool>(back)) << back.error().message();
  const std::vector<ColumnLayout>& cols = back.value().workbook.sheet(0).layout().columns;
  const auto at = std::find_if(cols.begin(), cols.end(), [](const ColumnLayout& c) { return c.first == 1U; });
  ASSERT_NE(at, cols.end());
  EXPECT_EQ(at->width, 10.85546875);
}

// A Mac en-US book stating 16 points opens under ja-JP at its Normal font's ja-JP height, 20 points, in both formats;
// an explicit customHeight and a Windows profile keep the stated figure.
TEST(SheetFormatPrRoundTrip, MacLoadStatesTheDefaultRowHeightItLaysOutAt) {
  const auto loaded_height = [](bool custom, ExcelProfile profile, bool binary) {
    Workbook src = Workbook::create_for_profile(ExcelProfile{ExcelHost::kMac365, ExcelLocale::kEnUS});
    SheetFormatDefaults& defaults = src.sheet(0).mutable_format_defaults();
    defaults.has_default_row_height = true;
    defaults.default_row_height = 16.0;
    defaults.custom_height = custom;
    io::ReadOptions options;
    options.profile = profile;
    auto bytes = binary ? io::xlsb::write_xlsb(src) : io::write_ooxml(src);
    if (!bytes) {
      ADD_FAILURE() << bytes.error().message();
      return -1.0;
    }
    if (binary) {
      auto back = io::xlsb::read_xlsb(test::span_of(bytes.value()), options);
      return back ? back.value().workbook.sheet(0).format_defaults().default_row_height : -1.0;
    }
    auto back = io::read_ooxml(test::span_of(bytes.value()), options);
    return back ? back.value().workbook.sheet(0).format_defaults().default_row_height : -1.0;
  };
  const ExcelProfile mac_ja{ExcelHost::kMac365, ExcelLocale::kJaJP};
  const ExcelProfile win_ja{ExcelHost::kWin365, ExcelLocale::kJaJP};
  for (const bool binary : {false, true}) {
    EXPECT_EQ(loaded_height(false, mac_ja, binary), 20.0) << binary;
    EXPECT_EQ(loaded_height(true, mac_ja, binary), 16.0) << binary;
    EXPECT_EQ(loaded_height(false, win_ja, binary), 16.0) << binary;
  }
}

// A non-custom width equal to an off-grid defaultColWidth is still the default once both are snapped.
TEST(SheetFormatPrRoundTrip, MacLoadClearsANonCustomWidthEqualToAnOffGridDefault) {
  const ExcelProfile mac{ExcelHost::kMac365, ExcelLocale::kJaJP};
  Workbook src = Workbook::create_for_profile(mac);
  SheetFormatDefaults& defaults = src.sheet(0).mutable_format_defaults();
  defaults.has_default_col_width = true;
  defaults.default_col_width = 10.75;
  ColumnLayout col;
  col.first = col.last = 2U;
  col.width = 10.75;
  col.has_width = true;
  col.outline_level = 1U;
  src.sheet(0).mutable_layout().columns.push_back(col);
  io::ReadOptions options;
  options.profile = mac;
  auto xlsx = io::write_ooxml(src);
  ASSERT_TRUE(static_cast<bool>(xlsx)) << xlsx.error().message();
  auto back = io::read_ooxml(test::span_of(xlsx.value()), options);
  ASSERT_TRUE(static_cast<bool>(back)) << back.error().message();
  for (const ColumnLayout& c : back.value().workbook.sheet(0).layout().columns) {
    EXPECT_FALSE(c.first <= 2U && 2U <= c.last && c.has_width) << c.width;
  }
}

}  // namespace
}  // namespace formulon
