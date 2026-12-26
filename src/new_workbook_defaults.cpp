#include "new_workbook_defaults.h"

#include <algorithm>
#include <array>
#include <cstddef>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "builtin_style_names.h"
#include "font_metrics.h"
#include "sheet.h"
#include "sheet_passthrough.h"
#include "styles.h"

namespace formulon {
namespace {

// The host-specific file versions differ only in rupBuild.
constexpr std::string_view kMacFileVersionXml =
    "<fileVersion appName=\"xl\" lastEdited=\"7\" lowestEdited=\"7\" rupBuild=\"11122\"/>";
constexpr std::string_view kWinFileVersionXml =
    "<fileVersion appName=\"xl\" lastEdited=\"7\" lowestEdited=\"7\" rupBuild=\"30430\"/>";
constexpr std::array<std::string_view, 7> kCalcFeatures = {
    "microsoft.com:RD",     "microsoft.com:Single",    "microsoft.com:FV",           "microsoft.com:CNMTM",
    "microsoft.com:LET_WF", "microsoft.com:LAMBDA_WF", "microsoft.com:ARRAYTEXT_WF",
};

constexpr NewSheetMargins kDefaultMargins = {
    "<pageMargins left=\"0.7\" right=\"0.7\" top=\"0.75\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\"/>",
    PageMargins{}};
// 20 mm as Excel stores it in the de-DE and pt-BR new-sheet top and bottom margins.
constexpr double kPageMargin20mmInches = 0.78740157499999996;
constexpr NewSheetMargins kDeMargins = {
    "<pageMargins left=\"0.7\" right=\"0.7\" top=\"0.78740157499999996\" bottom=\"0.78740157499999996\" "
    "header=\"0.3\" footer=\"0.3\"/>",
    PageMargins{ooxml_defaults::kPageMarginSideInches, ooxml_defaults::kPageMarginSideInches, kPageMargin20mmInches,
                kPageMargin20mmInches, ooxml_defaults::kPageMarginHeaderFooterInches,
                ooxml_defaults::kPageMarginHeaderFooterInches}};
constexpr NewSheetMargins kPtBrMargins = {
    "<pageMargins left=\"0.511811024\" right=\"0.511811024\" top=\"0.78740157499999996\" "
    "bottom=\"0.78740157499999996\" header=\"0.31496062000000002\" footer=\"0.31496062000000002\"/>",
    PageMargins{0.511811024, 0.511811024, kPageMargin20mmInches, kPageMargin20mmInches, 0.31496062000000002,
                0.31496062000000002}};

// @size-budget: 5 KB
// Indexed by `ExcelLocale`; values from Mac Excel 365 16.113 new workbooks (column words and totals labels
// 16.114). Windows profiles reuse the rows; their totals
// labels are estimates from the Mac measurement.
constexpr NewWorkbookDefaults kDefaults[] = {
    {"游ゴシック", 128, 6, false, 20, "Sheet1", &kDefaultMargins, "グラフ", "図", "テーブル", "列", "集計",
     "テキスト ボックス"},  // ja_JP
    {"Aptos Narrow", 0, 0, false, 16, "Sheet1", &kDefaultMargins, "Chart", "Picture", "Table", "Column", "Total",
     "TextBox"},  // en_US
    {"Aptos Narrow", 0, 0, false, 16, "Tabelle1", &kDeMargins, "Diagramm", "Grafik", "Tabelle", "Spalte", "Ergebnis",
     "Textfeld"},  // de_DE
    {"Aptos Narrow", 0, 0, false, 16, "Feuil1", &kDefaultMargins, "Graphique", "Image", "Tableau", "Colonne", "Total",
     "ZoneTexte"},                                                                                         // fr_FR
    {"等线", 134, 9, true, 16, "Sheet1", &kDefaultMargins, "图表", "图片", "表", "列", "汇总", "文本框"},  // zh_CN
    {"맑은 고딕", 129, 8, true, 18, "Sheet1", &kDefaultMargins, "차트", "그림", "표", "열", "요약",
     "TextBox"},  // ko_KR
    {"Tahoma", 222, 0, false, 15, "Sheet1", &kDefaultMargins, "แผนภูมิ", "รูปภาพ", "Table", "คอลัมน์", "ผลรวม",
     "กล่องข้อความ"},  // th_TH
    {"Aptos Narrow", 0, 0, false, 16, "Hoja1", &kDefaultMargins, "Gráfico", "Imagen", "Tabla", "Columna", "Total",
     "CuadroTexto"},  // es_ES
    {"Aptos Narrow", 0, 0, false, 16, "Hoja1", &kDefaultMargins, "Gráfico", "Imagen", "Tabla", "Columna", "Total",
     "CuadroTexto"},  // es_MX
    {"Aptos Narrow", 0, 0, false, 16, "Planilha1", &kPtBrMargins, "Gráfico", "Imagem", "Tabela", "Coluna", "Total",
     "TextBox"},  // pt_BR
    {"Aptos Narrow", 204, 0, false, 16, "Лист1", &kDefaultMargins, "Диаграмма", "Рисунок", "Таблица", "Столбец", "Итог",
     "Надпись"},  // ru_RU
    {"新細明體", 136, 9, true, 15, "工作表1", &kDefaultMargins, "圖表", "圖片", "表格", "欄", "合計",
     "文字方塊"},  // zh_TW
    {"Aptos Narrow", 0, 0, false, 16, "Foglio1", &kDefaultMargins, "Grafico", "Immagine", "Tabella", "Colonna",
     "Totale", "CasellaDiTesto"},  // it_IT
    {"Aptos Narrow", 0, 0, false, 16, "Blad1", &kDefaultMargins, "Grafiek", "Afbeelding", "Tabel", "Kolom", "Totaal",
     "Tekstvak"},  // nl_NL
};
static_assert(sizeof(kDefaults) / sizeof(kDefaults[0]) == static_cast<std::size_t>(ExcelLocale::kNlNL) + 1U,
              "one row per ExcelLocale");

/// `CellXf::vertical_align` ordinal of `center`.
constexpr std::uint8_t kVerticalCenter = 1U;

void center_vertically(CellXf& xf) {
  xf.vertical_align = kVerticalCenter;
  xf.has_vertical_align = true;
  xf.has_alignment = true;
}

}  // namespace

std::string_view new_workbook_file_version_xml(ExcelHost host) {
  return host == ExcelHost::kMac365 ? kMacFileVersionXml : kWinFileVersionXml;
}

std::vector<std::string> new_workbook_calc_features() {
  return {kCalcFeatures.begin(), kCalcFeatures.end()};
}

bool calc_features_trust_cached_values(const std::vector<std::string>& names) {
  constexpr std::size_t kRequired = 4U;
  for (std::size_t i = 0; i < kRequired; ++i) {
    if (std::find(names.begin(), names.end(), kCalcFeatures[i]) == names.end()) {
      return false;
    }
  }
  return true;
}

const NewWorkbookDefaults& new_workbook_defaults(ExcelLocale locale) {
  return kDefaults[static_cast<std::size_t>(locale)];
}

void apply_new_workbook_defaults(ExcelProfile profile, StylesTable& styles, Sheet& sheet) {
  const NewWorkbookDefaults& row = new_workbook_defaults(profile.locale);
  const bool mac = profile.host == ExcelHost::kMac365;

  styles.fonts.reserve(2U);
  FontRecord& body = styles.fonts[0];
  body.name = row.font_name;
  body.has_charset = row.charset != 0U;
  body.charset = row.charset;
  body.scheme = kFontSchemeMinor;

  if (row.phonetic_size != 0U) {
    // The phonetic font is the body face without a colour, at its own size.
    styles.fonts.push_back(FontRecord(body));
    styles.fonts.back().size = row.phonetic_size;
    center_vertically(styles.cell_style_xfs[0]);
    center_vertically(styles.cell_xfs[0]);
  }
  body.size = mac ? kNewWorkbookMacFontSize : kNewWorkbookWinFontSize;
  body.color.kind = ColorSpec::Kind::kTheme;
  body.color.theme = 1U;
  styles.cell_styles[0].name = builtin_style_name(0U, 0U, profile.locale);

  apply_new_sheet_defaults(profile, sheet);
}

void apply_new_sheet_defaults(ExcelProfile profile, Sheet& sheet) {
  const NewWorkbookDefaults& row = new_workbook_defaults(profile.locale);
  if (row.phonetic_size != 0U) {
    sheet.mutable_raw_extensions().push_back(
        WorksheetRawChild{static_cast<std::uint32_t>(worksheet_child::slot_of("phoneticPr")),
                          row.phonetic_no_conversion ? "<phoneticPr fontId=\"1\" type=\"noConversion\"/>"
                                                     : "<phoneticPr fontId=\"1\"/>"});
  }
  SheetFormatDefaults& format = sheet.mutable_format_defaults();
  if (profile.host == ExcelHost::kMac365) {
    format.base_col_width = kNewWorkbookMacBaseColWidth;
    format.default_row_height = row.mac_row_height;
  } else {
    // Measured for ja-JP's 游ゴシック 11; a face without a Windows measurement (Aptos Narrow) takes Calibri 11's,
    // an estimate.
    format.default_row_height = windows_row_height_pt(row.font_name, kNewWorkbookWinFontSize);
  }
  format.has_default_row_height = true;
  SheetPrintSettings& print = sheet.mutable_print_settings();
  print.page_margins_xml = row.margins->xml;
  print.page_margins = row.margins->values;
}

}  // namespace formulon
