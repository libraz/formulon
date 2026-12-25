// A sheet's printer-settings link (the `<pageSetup r:id>` and its
// relationship) is kept only together with the part it names. Without the
// part every spelling reads as no link: the model holds no id and no path,
// so the xlsb save reports nothing lost and the C API refuses a
// `<pageSetup r:id>` on the sheet.

#include <cstdint>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "gtest/gtest.h"
#include "io/ooxml_defs.h"
#include "io/ooxml_reader.h"
#include "io/xlsb/print_records.h"
#include "io/zip_reader.h"
#include "sheet.h"
#include "support/ooxml_package_fixture.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace {

constexpr std::string_view kPrinterPart = "xl/printerSettings/printerSettings1.bin";

std::string SheetRels(std::string_view rel) {
  return std::string(
             "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
             "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">") +
         std::string(rel) + "</Relationships>";
}

std::string PrinterRel(bool external) {
  return "<Relationship Id=\"rId1\" Type=\"" + std::string(kRelPrinterSettings) +
         "\" Target=\"../printerSettings/printerSettings1.bin\"" + (external ? " TargetMode=\"External\"/>" : "/>");
}

/// One sheet whose `<pageSetup>` names `rId1`, with `sheet_rels` (none when empty) and the printer part when
/// `with_part`.
SheetPrintSettings LoadPrint(std::string_view sheet_rels, bool with_part) {
  const std::string sheet_xml =
      "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" "
      "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">"
      "<sheetData/><pageSetup orientation=\"landscape\" r:id=\"rId1\"/></worksheet>";
  const std::string rels = SheetRels(sheet_rels);
  std::vector<std::pair<const char*, std::string_view>> extra;
  if (!sheet_rels.empty()) {
    extra.emplace_back("xl/worksheets/_rels/sheet1.xml.rels", rels);
  }
  if (with_part) {
    extra.emplace_back(kPrinterPart.data(), "printer");
  }
  const std::vector<std::uint8_t> bytes =
      test::BuildOoxmlPackage(test::OoxmlContentTypes(test::kXlsxWorkbookContentType), sheet_xml,
                              test::kOneSheetWorkbookXml, test::kOneSheetWorkbookRels, extra);
  auto loaded = read_ooxml(ByteSpan{bytes.data(), bytes.size()});
  EXPECT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;
  return loaded ? loaded.value().workbook.sheet(0).print_settings() : SheetPrintSettings{};
}

TEST(PrinterSettingsLink, PresentPartKeepsTheLink) {
  const SheetPrintSettings print = LoadPrint(PrinterRel(/*external=*/false), /*with_part=*/true);
  EXPECT_EQ(print.printer_settings_rid, "rId1");
  EXPECT_EQ(print.printer_settings_path, kPrinterPart);
  EXPECT_TRUE(xlsb::has_deferred_print_settings(print));
}

TEST(PrinterSettingsLink, NoPartLeavesNoLink) {
  struct Case {
    const char* name;
    std::string rels;
  };
  const Case cases[] = {
      {"relationship to a missing part", PrinterRel(/*external=*/false)},
      {"External relationship", PrinterRel(/*external=*/true)},
      {"no relationship", ""},
  };
  for (const Case& c : cases) {
    SCOPED_TRACE(c.name);
    const SheetPrintSettings print = LoadPrint(c.rels, /*with_part=*/false);
    EXPECT_EQ(print.printer_settings_rid, "");
    EXPECT_EQ(print.printer_settings_path, "");
    EXPECT_FALSE(xlsb::has_deferred_print_settings(print));
  }
}

}  // namespace
}  // namespace io
}  // namespace formulon
