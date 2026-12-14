//
// What a new Excel workbook starts as in each UI locale: Normal font,
// phonetic font, first sheet name, row metrics and page
// margins. Values are those of the empty workbooks Mac Excel 365 saves per
// locale; Windows reuses them with its own body size and leaves the row
// metrics to the engine defaults. Calculation properties (file version, calc id,
// feature list) are Excel 365's; the file version is per host.

#ifndef FORMULON_NEW_WORKBOOK_DEFAULTS_H_
#define FORMULON_NEW_WORKBOOK_DEFAULTS_H_

#include <cstdint>
#include <string>
#include <string_view>
#include <vector>

#include "excel_profile.h"
#include "sheet_layout.h"

namespace formulon {

class Sheet;
struct StylesTable;

/// Body (font 0) size of a new workbook, in points, per host.
constexpr double kNewWorkbookMacFontSize = 12.0;
constexpr double kNewWorkbookWinFontSize = 11.0;

/// `sheetFormatPr baseColWidth` of a new Mac workbook, in characters.
constexpr double kNewWorkbookMacBaseColWidth = 10.0;

/// Page margins of a new sheet and the `<pageMargins>` element Excel writes
/// for them.
struct NewSheetMargins {
  const char* xml;
  PageMargins values;
};

/// One locale's row of the new-workbook table.
struct NewWorkbookDefaults {
  const char* font_name;  ///< Font 0 and phonetic font face.
  /// `<charset>` of font 0 and the phonetic font; 0 when Excel writes none.
  std::uint8_t charset;
  /// Phonetic font (font 1) size in points; 0 when the locale has none. A
  /// locale with a phonetic font also centres cells vertically.
  std::uint8_t phonetic_size;
  bool phonetic_no_conversion;  ///< `phoneticPr type="noConversion"`.
  std::uint8_t mac_row_height;  ///< Mac `defaultRowHeight`, points.
  const char* sheet_name;
  const NewSheetMargins* margins;
  const char* chart_word;                     ///< Default chart name word ("Chart 1").
  const char* picture_word;                   ///< Default picture name word.
  const char* table_word;                     ///< Default table name word.
  const char* column_word;                    ///< Default table column name word ("Column1").
  const char* totals_label;                   ///< Table totals row label a never-shown totals row starts with.
  const char* text_box_word;                  ///< Default text box name word ("TextBox 1").
  const char* straight_connector_word;        ///< Default straight connector name word.
  const char* straight_arrow_connector_word;  ///< Default straight arrow connector name word.
  const char* elbow_connector_word;           ///< Default elbow connector name word.
  const char* curved_connector_word;          ///< Default curved connector name word.
};

/// The table row for `locale`.
const NewWorkbookDefaults& new_workbook_defaults(ExcelLocale locale);

/// Applies `profile`'s row to the seeded style table and first sheet of a
/// new workbook: font 0 / font 1, the xf alignment, the Normal style name (from the built-in name table),
/// the sheet row metrics, page margins and `phoneticPr`.
void apply_new_workbook_defaults(ExcelProfile profile, StylesTable& styles, Sheet& sheet);

/// Applies the sheet half of `profile`'s row to a sheet added to a new
/// workbook later: the row metrics, page margins and `phoneticPr` its
/// first sheet received.
void apply_new_sheet_defaults(ExcelProfile profile, Sheet& sheet);

/// File-version element a new workbook carries for its host.
std::string_view new_workbook_file_version_xml(ExcelHost host);

/// Calculation-feature names a new workbook carries in Excel's order.
std::vector<std::string> new_workbook_calc_features();

}  // namespace formulon

#endif  // FORMULON_NEW_WORKBOOK_DEFAULTS_H_
