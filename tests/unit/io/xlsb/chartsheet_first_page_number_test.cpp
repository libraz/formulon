// A chartsheet's `<pageSetup>` as BrtCsPageSetup and back: the 16-bit first page
// number, which past its field is not converted rather than written wrapped, and
// attributes stated at their defaults.

#include <string>
#include <string_view>

#include "gtest/gtest.h"
#include "io/xlsb/chartsheet_records.h"
#include "io/zip_reader.h"
#include "theme.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

std::string ChartsheetWithPageSetup(std::string_view attributes) {
  return std::string(
             "<chartsheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetPr/>"
             "<pageSetup ") +
         std::string(attributes) + "/></chartsheet>";
}

std::string ChartsheetWithFirstPage(std::string_view first) {
  return ChartsheetWithPageSetup("firstPageNumber=\"" + std::string(first) + "\" useFirstPageNumber=\"1\"");
}

/// The `<chartsheet>` an .xlsx save writes back for the records `xml` converts to.
std::string RoundTrip(const ChartsheetBin& bin) {
  auto back = chartsheet_xml_from_records(ByteSpan{bin.bytes.data(), bin.bytes.size()});
  EXPECT_TRUE(static_cast<bool>(back)) << (back ? "" : back.error().message);
  EXPECT_EQ(back ? back.value().unconverted : 0U, 0U);
  return back ? back.value().xml : std::string();
}

TEST(XlsbChartsheetFirstPageNumber, FieldMaximumConverts) {
  auto bin = chartsheet_records_from_xml(ChartsheetWithFirstPage("65535"), default_theme());
  ASSERT_TRUE(static_cast<bool>(bin)) << bin.error().message;
  EXPECT_EQ(bin.value().unconverted, 0U);
  EXPECT_NE(RoundTrip(bin.value()).find("firstPageNumber=\"65535\""), std::string::npos);
}

TEST(XlsbChartsheetFirstPageNumber, PastTheFieldIsNotConverted) {
  auto bin = chartsheet_records_from_xml(ChartsheetWithFirstPage("70000"), default_theme());
  ASSERT_TRUE(static_cast<bool>(bin)) << bin.error().message;
  EXPECT_EQ(bin.value().unconverted, 1U);
  EXPECT_EQ(RoundTrip(bin.value()).find("firstPageNumber"), std::string::npos);
}

TEST(XlsbChartsheetPageSetup, AttributesAtTheirDefaultsKeepTheOthers) {
  constexpr const char* kLandscape = "<pageSetup paperSize=\"9\" orientation=\"landscape\"/>";
  constexpr const char* kPortrait = "<pageSetup paperSize=\"9\" orientation=\"portrait\"/>";
  const struct {
    const char* attributes;
    const char* saved;
  } cases[] = {
      {"paperSize=\"9\" orientation=\"landscape\" blackAndWhite=\"0\"", kLandscape},
      {"paperSize=\"9\" orientation=\"landscape\" draft=\"false\"", kLandscape},
      {"paperSize=\"9\" firstPageNumber=\"1\" orientation=\"landscape\" useFirstPageNumber=\"0\"", kLandscape},
      {"paperSize=\"9\" orientation=\"landscape\" usePrinterDefaults=\"0\"", kLandscape},
      {"xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" paperSize=\"9\" "
       "orientation=\"landscape\"",
       kLandscape},
      {"paperSize=\"9\" orientation=\"default\"", kPortrait},
  };
  for (const auto& c : cases) {
    SCOPED_TRACE(c.attributes);
    auto bin = chartsheet_records_from_xml(ChartsheetWithPageSetup(c.attributes), default_theme());
    ASSERT_TRUE(static_cast<bool>(bin)) << bin.error().message;
    EXPECT_EQ(bin.value().unconverted, 0U);
    EXPECT_NE(RoundTrip(bin.value()).find(c.saved), std::string::npos);
  }
}

TEST(XlsbChartsheetPageSetup, AnUnusedFirstPageNumberKeepsThePageSetup) {
  auto bin = chartsheet_records_from_xml(ChartsheetWithPageSetup("firstPageNumber=\"5\" orientation=\"landscape\""),
                                         default_theme());
  ASSERT_TRUE(static_cast<bool>(bin)) << bin.error().message;
  EXPECT_EQ(bin.value().unconverted, 0U);
  EXPECT_NE(RoundTrip(bin.value()).find("<pageSetup firstPageNumber=\"5\" orientation=\"landscape\"/>"),
            std::string::npos);
}

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
