// `Workbook::create_for_profile` checked against the empty workbooks Mac
// Excel 365 saves in each UI locale. Every expected value below is copied
// from those captures, never from engine output.

#include "new_workbook_defaults.h"

#include <cstdint>
#include <iterator>
#include <string>
#include <vector>

#include "excel_profile.h"
#include "font_metrics.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "pugixml.hpp"
#include "sheet_passthrough.h"
#include "styles.h"
#include "support/roundtrip_symmetry.h"
#include "theme.h"
#include "workbook.h"

namespace formulon {
namespace {

/// What Excel writes into a new workbook for one locale.
struct Captured {
  const char* profile_id;
  const char* font_name;
  int charset;                ///< 0 when font 0 carries no `<charset>`.
  int phonetic_size;          ///< 0 when there is no phonetic font.
  const char* phonetic_type;  ///< `phoneticPr type`, nullptr when absent or no phoneticPr.
  const char* normal_name;
  double row_height;
  const char* sheet_name;
  double margin_lr;
  double margin_tb;
  double margin_hf;
};

constexpr double kTb787 = 0.78740157499999996;

const Captured kMac[] = {
    {"mac-365-en_US", "Aptos Narrow", 0, 0, nullptr, "Normal", 16, "Sheet1", 0.7, 0.75, 0.3},
    {"mac-365-de_DE", "Aptos Narrow", 0, 0, nullptr, "Standard", 16, "Tabelle1", 0.7, kTb787, 0.3},
    {"mac-365-fr_FR", "Aptos Narrow", 0, 0, nullptr, "Normal", 16, "Feuil1", 0.7, 0.75, 0.3},
    {"mac-365-es_ES", "Aptos Narrow", 0, 0, nullptr, "Normal", 16, "Hoja1", 0.7, 0.75, 0.3},
    {"mac-365-es_MX", "Aptos Narrow", 0, 0, nullptr, "Normal", 16, "Hoja1", 0.7, 0.75, 0.3},
    {"mac-365-it_IT", "Aptos Narrow", 0, 0, nullptr, "Normale", 16, "Foglio1", 0.7, 0.75, 0.3},
    {"mac-365-nl_NL", "Aptos Narrow", 0, 0, nullptr, "Standaard", 16, "Blad1", 0.7, 0.75, 0.3},
    {"mac-365-pt_BR", "Aptos Narrow", 0, 0, nullptr, "Normal", 16, "Planilha1", 0.511811024, kTb787,
     0.31496062000000002},
    {"mac-365-ru_RU", "Aptos Narrow", 204, 0, nullptr, "Обычный", 16, "Лист1", 0.7, 0.75, 0.3},
    {"mac-365-th_TH", "Tahoma", 222, 0, nullptr, "ปกติ", 15, "Sheet1", 0.7, 0.75, 0.3},
    {"mac-365-ja_JP", "游ゴシック", 128, 6, nullptr, "標準", 20, "Sheet1", 0.7, 0.75, 0.3},
    {"mac-365-ko_KR", "맑은 고딕", 129, 8, "noConversion", "표준", 18, "Sheet1", 0.7, 0.75, 0.3},
    {"mac-365-zh_CN", "等线", 134, 9, "noConversion", "常规", 16, "Sheet1", 0.7, 0.75, 0.3},
    {"mac-365-zh_TW", "新細明體", 136, 9, "noConversion", "一般", 15, "工作表1", 0.7, 0.75, 0.3},
};

ExcelProfile ProfileOf(const char* id) {
  ExcelProfile profile;
  EXPECT_TRUE(parse_excel_profile_id(id, &profile)) << id;
  return profile;
}

std::vector<std::uint8_t> Save(const Workbook& wb) {
  auto bytes = wb.save();
  EXPECT_TRUE(static_cast<bool>(bytes));
  return bytes ? std::move(bytes.value()) : std::vector<std::uint8_t>();
}

void LoadPart(const std::vector<std::uint8_t>& pkg, const char* name, pugi::xml_document* doc) {
  std::string xml;
  ASSERT_TRUE(test::extract_part(io::ByteSpan{pkg.data(), pkg.size()}, name, &xml));
  ASSERT_TRUE(test::parse_xml(xml, doc));
}

pugi::xml_node Nth(const pugi::xml_node& parent, const char* name, std::size_t index) {
  std::size_t i = 0;
  for (pugi::xml_node child : parent.children(name)) {
    if (i++ == index) {
      return child;
    }
  }
  return pugi::xml_node();
}

/// Checks the written `styles.xml` against one capture row (`<color>` of the
/// phonetic font is not compared: the writer always emits one).
void ExpectStylesXml(const pugi::xml_document& doc, const Captured& c, double body_size) {
  const pugi::xml_node sheet = doc.child("styleSheet");
  const pugi::xml_node fonts = sheet.child("fonts");
  const std::size_t font_count =
      static_cast<std::size_t>(std::distance(fonts.children("font").begin(), fonts.children("font").end()));
  EXPECT_EQ(font_count, c.phonetic_size != 0 ? 2U : 1U);

  const pugi::xml_node font0 = Nth(fonts, "font", 0);
  EXPECT_EQ(font0.child("sz").attribute("val").as_double(), body_size);
  EXPECT_STREQ(font0.child("color").attribute("theme").value(), "1");
  EXPECT_STREQ(font0.child("name").attribute("val").value(), c.font_name);
  EXPECT_STREQ(font0.child("family").attribute("val").value(), "2");
  if (c.charset != 0) {
    EXPECT_EQ(font0.child("charset").attribute("val").as_int(), c.charset);
  } else {
    EXPECT_FALSE(font0.child("charset"));
  }
  EXPECT_STREQ(font0.child("scheme").attribute("val").value(), "minor");

  if (c.phonetic_size != 0) {
    const pugi::xml_node font1 = Nth(fonts, "font", 1);
    EXPECT_EQ(font1.child("sz").attribute("val").as_double(), c.phonetic_size);
    EXPECT_STREQ(font1.child("name").attribute("val").value(), c.font_name);
    EXPECT_STREQ(font1.child("family").attribute("val").value(), "2");
    EXPECT_EQ(font1.child("charset").attribute("val").as_int(), c.charset);
    EXPECT_STREQ(font1.child("scheme").attribute("val").value(), "minor");
  }

  for (const char* section : {"cellStyleXfs", "cellXfs"}) {
    const pugi::xml_node xf = sheet.child(section).child("xf");
    ASSERT_TRUE(xf) << section;
    EXPECT_FALSE(xf.attribute("applyAlignment")) << section;
    if (c.phonetic_size != 0) {
      EXPECT_STREQ(xf.child("alignment").attribute("vertical").value(), "center") << section;
    } else {
      EXPECT_FALSE(xf.child("alignment")) << section;
    }
  }

  const pugi::xml_node style = sheet.child("cellStyles").child("cellStyle");
  EXPECT_STREQ(style.attribute("name").value(), c.normal_name);
  EXPECT_STREQ(style.attribute("builtinId").value(), "0");
}

/// Checks the written `sheet1.xml`: the default row height is `row_height`, and `mac` selects the Mac base column
/// width, which a Windows book leaves unset.
void ExpectSheetXml(const pugi::xml_document& doc, const Captured& c, bool mac, double row_height) {
  const pugi::xml_node ws = doc.child("worksheet");
  const pugi::xml_node fmt = ws.child("sheetFormatPr");
  EXPECT_EQ(fmt.attribute("defaultRowHeight").as_double(), row_height);
  if (mac) {
    EXPECT_EQ(fmt.attribute("baseColWidth").as_double(), 10.0);
  } else {
    EXPECT_FALSE(fmt.attribute("baseColWidth"));
  }

  const pugi::xml_node phonetic = ws.child("phoneticPr");
  if (c.phonetic_size != 0) {
    ASSERT_TRUE(phonetic);
    EXPECT_STREQ(phonetic.attribute("fontId").value(), "1");
    if (c.phonetic_type != nullptr) {
      EXPECT_STREQ(phonetic.attribute("type").value(), c.phonetic_type);
    } else {
      EXPECT_FALSE(phonetic.attribute("type"));
    }
    // Schema order: after sheetData, before pageMargins.
    EXPECT_STREQ(phonetic.previous_sibling().name(), "sheetData");
    EXPECT_STREQ(phonetic.next_sibling().name(), "pageMargins");
  } else {
    EXPECT_FALSE(phonetic);
  }

  const pugi::xml_node margins = ws.child("pageMargins");
  ASSERT_TRUE(margins);
  EXPECT_EQ(margins.attribute("left").as_double(), c.margin_lr);
  EXPECT_EQ(margins.attribute("right").as_double(), c.margin_lr);
  EXPECT_EQ(margins.attribute("top").as_double(), c.margin_tb);
  EXPECT_EQ(margins.attribute("bottom").as_double(), c.margin_tb);
  EXPECT_EQ(margins.attribute("header").as_double(), c.margin_hf);
  EXPECT_EQ(margins.attribute("footer").as_double(), c.margin_hf);
}

void ExpectWorkbookXmlSheetName(const pugi::xml_document& doc, const Captured& c) {
  EXPECT_STREQ(doc.child("workbook").child("sheets").child("sheet").attribute("name").value(), c.sheet_name);
}

/// Checks the model a reload of the saved package produces.
void ExpectReloaded(const Workbook& wb, const Captured& c) {
  const StylesTable& styles = wb.styles();
  ASSERT_FALSE(styles.fonts.empty());
  EXPECT_EQ(styles.fonts[0].scheme, 2U);
  EXPECT_EQ(styles.fonts[0].name, c.font_name);
  if (c.phonetic_size != 0) {
    ASSERT_EQ(styles.fonts.size(), 2U);
    EXPECT_EQ(styles.fonts[1].name, c.font_name);
    EXPECT_EQ(styles.fonts[1].size, c.phonetic_size);
    EXPECT_EQ(styles.fonts[1].charset, c.charset);
    EXPECT_EQ(styles.fonts[1].scheme, 2U);
  } else {
    EXPECT_EQ(styles.fonts.size(), 1U);
  }
  const std::uint8_t vertical = c.phonetic_size != 0 ? 1U : 2U;  // center : bottom
  ASSERT_FALSE(styles.cell_style_xfs.empty());
  ASSERT_FALSE(styles.cell_xfs.empty());
  EXPECT_EQ(styles.cell_style_xfs[0].vertical_align, vertical);
  EXPECT_EQ(styles.cell_xfs[0].vertical_align, vertical);
  ASSERT_FALSE(styles.cell_styles.empty());
  EXPECT_EQ(styles.cell_styles[0].name, c.normal_name);

  ASSERT_EQ(wb.sheet_count(), 1U);
  EXPECT_EQ(wb.sheet(0).name(), c.sheet_name);
  bool found_phonetic = false;
  for (const WorksheetRawChild& child : wb.sheet(0).raw_extensions()) {
    if (child.slot == worksheet_child::slot_of("phoneticPr")) {
      found_phonetic = true;
      EXPECT_NE(child.xml.find("fontId=\"1\""), std::string::npos) << child.xml;
    }
  }
  EXPECT_EQ(found_phonetic, c.phonetic_size != 0);
}

void CheckProfile(const Captured& c, const char* profile_id, bool mac, double row_height) {
  SCOPED_TRACE(profile_id);
  const ExcelProfile profile = ProfileOf(profile_id);
  const Workbook wb = Workbook::create_for_profile(profile);
  EXPECT_TRUE(same_profile(wb.excel_profile(), profile));

  const std::vector<std::uint8_t> pkg = Save(wb);
  ASSERT_FALSE(pkg.empty());
  pugi::xml_document styles;
  pugi::xml_document sheet;
  pugi::xml_document book;
  LoadPart(pkg, "xl/styles.xml", &styles);
  LoadPart(pkg, "xl/worksheets/sheet1.xml", &sheet);
  LoadPart(pkg, "xl/workbook.xml", &book);
  ExpectStylesXml(styles, c, mac ? 12.0 : 11.0);
  ExpectSheetXml(sheet, c, mac, row_height);
  ExpectWorkbookXmlSheetName(book, c);

  // Scheme font names resolve for the profile a book is opened under, so reload under the same one.
  io::ReadOptions options;
  options.profile = profile;
  auto reloaded = io::read_ooxml(io::ByteSpan{pkg.data(), pkg.size()}, options);
  ASSERT_TRUE(static_cast<bool>(reloaded));
  ExpectReloaded(reloaded.value().workbook, c);
}

TEST(NewWorkbookDefaults, MacProfilesMatchExcelCaptures) {
  for (const Captured& c : kMac) {
    CheckProfile(c, c.profile_id, /*mac=*/true, c.row_height);
  }
}

// Windows Excel 365 at 100% display scaling: 游ゴシック 11 stands 18.75 pt high (measured); Aptos Narrow has no Windows
// measurement and takes Calibri 11's 15 pt.
TEST(NewWorkbookDefaults, WindowsEstimateUsesBodySize11AndEngineRowMetrics) {
  CheckProfile(kMac[10], "win-365-ja_JP", /*mac=*/false, 18.75);
  CheckProfile(kMac[0], "win-365-en_US", /*mac=*/false, 15.0);
}

// The row height a new Mac sheet stores is the one the width table gives its Normal font, so the two cannot drift.
TEST(NewWorkbookDefaults, MacDefaultRowHeightIsTheNormalFontsAutomaticRowHeight) {
  for (const Captured& c : kMac) {
    SCOPED_TRACE(c.profile_id);
    const ExcelProfile profile = ProfileOf(c.profile_id);
    const Workbook wb = Workbook::create_for_profile(profile);
    const NormalFontMetrics metrics = normal_font_metrics(wb.styles(), wb.load_theme().theme, profile);
    EXPECT_TRUE(metrics.row_height_calibrated);
    EXPECT_EQ(wb.sheet(0).format_defaults().default_row_height, metrics.row_height_pt);
  }
}

TEST(NewWorkbookDefaults, AddedSheetsMatchTheFirstSheet) {
  for (const char* id : {"mac-365-ja_JP", "mac-365-ko_KR", "mac-365-de_DE", "win-365-ja_JP"}) {
    SCOPED_TRACE(id);
    const ExcelProfile profile = ProfileOf(id);
    const bool mac = profile.host == ExcelHost::kMac365;
    const Captured* c = nullptr;
    for (const Captured& row : kMac) {
      if (ProfileOf(row.profile_id).locale == profile.locale) {
        c = &row;
      }
    }
    ASSERT_NE(c, nullptr);
    Workbook wb = Workbook::create_for_profile(profile);
    ASSERT_TRUE(static_cast<bool>(wb.add_sheet_validated("Second")));
    ASSERT_TRUE(static_cast<bool>(wb.add_sheet_validated("Third")));
    const std::vector<std::uint8_t> pkg = Save(wb);
    ASSERT_FALSE(pkg.empty());
    for (const char* part : {"xl/worksheets/sheet2.xml", "xl/worksheets/sheet3.xml"}) {
      SCOPED_TRACE(part);
      pugi::xml_document sheet;
      LoadPart(pkg, part, &sheet);
      ExpectSheetXml(sheet, *c, mac, mac ? c->row_height : 18.75);
    }
  }
}

TEST(NewWorkbookDefaults, AddedSheetsKeepTheCreationProfileAfterAProfileSwitch) {
  Workbook wb = Workbook::create_for_profile(ProfileOf("mac-365-ja_JP"));
  wb.set_excel_profile(ProfileOf("win-365-en_US"));
  ASSERT_TRUE(static_cast<bool>(wb.add_sheet_validated("Second")));
  const Sheet& first = wb.sheet(0);
  const Sheet& second = wb.sheet(1);
  EXPECT_TRUE(second.format_defaults().has_default_row_height);
  EXPECT_EQ(second.format_defaults().default_row_height, first.format_defaults().default_row_height);
  EXPECT_EQ(second.print_settings().page_margins_xml, first.print_settings().page_margins_xml);
  EXPECT_EQ(second.raw_extensions().size(), first.raw_extensions().size());
}

TEST(NewWorkbookDefaults, PlainAndLoadedWorkbooksAddBareSheets) {
  Workbook plain = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(plain.add_sheet_validated("Second")));
  EXPECT_FALSE(plain.sheet(1).format_defaults().has_default_row_height);
  EXPECT_TRUE(plain.sheet(1).print_settings().page_margins_xml.empty());

  const std::vector<std::uint8_t> pkg = Save(Workbook::create_for_profile(ProfileOf("mac-365-ja_JP")));
  auto loaded = io::read_ooxml(io::ByteSpan{pkg.data(), pkg.size()});
  ASSERT_TRUE(static_cast<bool>(loaded));
  Workbook& wb = loaded.value().workbook;
  ASSERT_TRUE(static_cast<bool>(wb.add_sheet_validated("Second")));
  EXPECT_FALSE(wb.sheet(1).format_defaults().has_default_row_height);
  EXPECT_TRUE(wb.sheet(1).raw_extensions().empty());
}

TEST(NewWorkbookDefaults, CreateIsUnchanged) {
  const Workbook wb = Workbook::create();
  ASSERT_EQ(wb.styles().fonts.size(), 1U);
  EXPECT_EQ(wb.styles().fonts[0].name, "Calibri");
  EXPECT_EQ(wb.styles().fonts[0].size, 11.0);
  EXPECT_EQ(wb.styles().fonts[0].scheme, 0U);
  EXPECT_EQ(wb.styles().cell_styles[0].name, "Normal");
  EXPECT_EQ(wb.sheet(0).name(), "Sheet1");
  EXPECT_TRUE(wb.sheet(0).raw_extensions().empty());
  EXPECT_TRUE(wb.sheet(0).print_settings().page_margins_xml.empty());
  EXPECT_TRUE(same_profile(wb.excel_profile(), default_excel_profile()));
}

TEST(NewWorkbookDefaults, CalcPropertiesFollowTheHost) {
  const std::vector<std::string> calc_features = {
      "microsoft.com:RD",     "microsoft.com:Single",    "microsoft.com:FV",          "microsoft.com:CNMTM",
      "microsoft.com:LET_WF", "microsoft.com:LAMBDA_WF", "microsoft.com:ARRAYTEXT_WF"};
  for (const auto& entry : detail::kExcelProfileIds) {
    SCOPED_TRACE(entry.id);
    Workbook workbook = Workbook::create_for_profile(entry.profile);
    const std::string expected_file_version =
        entry.profile.host == ExcelHost::kMac365
            ? "<fileVersion appName=\"xl\" lastEdited=\"7\" lowestEdited=\"7\" rupBuild=\"11122\"/>"
            : "<fileVersion appName=\"xl\" lastEdited=\"7\" lowestEdited=\"7\" rupBuild=\"30430\"/>";
    EXPECT_EQ(workbook.file_version_xml(), expected_file_version);
    ASSERT_TRUE(workbook.calc_options().has_calc_id);
    EXPECT_EQ(workbook.calc_options().calc_id, kCurrentExcelCalcId);
    EXPECT_EQ(workbook.calc_features(), calc_features);

    const std::string original_file_version = workbook.file_version_xml();
    const std::uint32_t original_calc_id = workbook.calc_options().calc_id;
    const std::vector<std::string> original_features = workbook.calc_features();
    ExcelProfile other_host = entry.profile;
    other_host.host = entry.profile.host == ExcelHost::kMac365 ? ExcelHost::kWin365 : ExcelHost::kMac365;
    workbook.set_excel_profile(other_host);
    EXPECT_EQ(workbook.file_version_xml(), original_file_version);
    EXPECT_TRUE(workbook.calc_options().has_calc_id);
    EXPECT_EQ(workbook.calc_options().calc_id, original_calc_id);
    EXPECT_EQ(workbook.calc_features(), original_features);
  }
}

// Excel trusts a file's cached values only with the four features spelled with their `microsoft.com:` prefix.
TEST(NewWorkbookDefaults, CachedValuesNeedTheFourPrefixedCalcFeatures) {
  EXPECT_TRUE(calc_features_trust_cached_values(
      {"microsoft.com:RD", "microsoft.com:Single", "microsoft.com:FV", "microsoft.com:CNMTM"}));
  EXPECT_TRUE(calc_features_trust_cached_values(
      {"microsoft.com:CNMTM", "microsoft.com:LET_WF", "microsoft.com:FV", "microsoft.com:Single", "microsoft.com:RD"}));
  EXPECT_FALSE(calc_features_trust_cached_values({"RD", "Single", "FV", "CNMTM"}));
  EXPECT_FALSE(calc_features_trust_cached_values({"microsoft.com:RD", "microsoft.com:Single", "microsoft.com:FV"}));
  EXPECT_FALSE(calc_features_trust_cached_values({}));
}

TEST(NewWorkbookDefaults, NormalStyleXfIncludesEveryGroup) {
  const Workbook plain = Workbook::create();
  const Workbook localized = Workbook::create_for_profile(ProfileOf("mac-365-ja_JP"));
  for (const Workbook* wb : {&plain, &localized}) {
    ASSERT_FALSE(wb->styles().cell_style_xfs.empty());
    const CellXf& normal = wb->styles().cell_style_xfs[0];
    EXPECT_TRUE(normal.apply_number_format);
    EXPECT_TRUE(normal.apply_font);
    EXPECT_TRUE(normal.apply_fill);
    EXPECT_TRUE(normal.apply_border);
    EXPECT_TRUE(normal.apply_alignment);
    EXPECT_TRUE(normal.apply_protection);
  }
}

}  // namespace
}  // namespace formulon
