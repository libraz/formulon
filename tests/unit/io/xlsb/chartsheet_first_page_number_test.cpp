// BrtCsPageSetup stores a chartsheet's first page number in a 16-bit field.
// A `firstPageNumber` past it is not converted rather than written wrapped.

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

std::string ChartsheetWithFirstPage(std::string_view first) {
  return std::string(
             "<chartsheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetPr/>"
             "<pageSetup firstPageNumber=\"") +
         std::string(first) + "\" useFirstPageNumber=\"1\"/></chartsheet>";
}

/// The `<chartsheet>` an .xlsx save writes back for the records `xml` converts to.
std::string RoundTrip(const ChartsheetBin& bin) {
  auto back = chartsheet_xml_from_records(ByteSpan{bin.bytes.data(), bin.bytes.size()});
  EXPECT_TRUE(static_cast<bool>(back)) << back.error().message;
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

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
