// A chartsheet's `<pageSetup>` as BrtCsPageSetup and back: the 16-bit first page
// number, which past its field is not converted rather than written wrapped, and
// attributes stated at their defaults.

#include <algorithm>
#include <cstdint>
#include <string>
#include <string_view>
#include <vector>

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
  EXPECT_TRUE(static_cast<bool>(back)) << (back ? "" : back.error().message());
  EXPECT_EQ(back ? back.value().unconverted : 0U, 0U);
  return back ? back.value().xml : std::string();
}

TEST(XlsbChartsheetFirstPageNumber, FieldMaximumConverts) {
  auto bin = chartsheet_records_from_xml(ChartsheetWithFirstPage("65535"), default_theme());
  ASSERT_TRUE(static_cast<bool>(bin)) << bin.error().message();
  EXPECT_EQ(bin.value().unconverted, 0U);
  EXPECT_NE(RoundTrip(bin.value()).find("firstPageNumber=\"65535\""), std::string::npos);
}

TEST(XlsbChartsheetFirstPageNumber, PastTheFieldIsNotConverted) {
  auto bin = chartsheet_records_from_xml(ChartsheetWithFirstPage("70000"), default_theme());
  ASSERT_TRUE(static_cast<bool>(bin)) << bin.error().message();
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
      {"paperSize=\"9\" orientation=\"landscape\" usePrinterDefaults=\"1\"", kLandscape},
      {"xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" paperSize=\"9\" "
       "orientation=\"landscape\"",
       kLandscape},
      {"paperSize=\"9\" orientation=\"default\"", kPortrait},
  };
  for (const auto& c : cases) {
    SCOPED_TRACE(c.attributes);
    auto bin = chartsheet_records_from_xml(ChartsheetWithPageSetup(c.attributes), default_theme());
    ASSERT_TRUE(static_cast<bool>(bin)) << bin.error().message();
    EXPECT_EQ(bin.value().unconverted, 0U);
    EXPECT_NE(RoundTrip(bin.value()).find(c.saved), std::string::npos);
  }
}

TEST(XlsbChartsheetPageSetup, AnUnusedFirstPageNumberKeepsThePageSetup) {
  auto bin = chartsheet_records_from_xml(ChartsheetWithPageSetup("firstPageNumber=\"5\" orientation=\"landscape\""),
                                         default_theme());
  ASSERT_TRUE(static_cast<bool>(bin)) << bin.error().message();
  EXPECT_EQ(bin.value().unconverted, 0U);
  EXPECT_NE(RoundTrip(bin.value()).find("<pageSetup firstPageNumber=\"5\" orientation=\"landscape\"/>"),
            std::string::npos);
}

// The payloads and the elements are Excel's own; the last is the element of the others saved again.
TEST(XlsbChartsheetPageSetup, ZeroCopiesAndNoPrinterDefaultsHaveTheirRecordForm) {
  constexpr const char* kNoDefaults =
      "<pageSetup paperSize=\"0\" orientation=\"portrait\" usePrinterDefaults=\"0\" horizontalDpi=\"0\" "
      "verticalDpi=\"0\" copies=\"0\"/>";
  const std::vector<std::uint8_t> no_defaults = {0, 0, 0, 0, 0, 0, 0, 0, 0,    0,    0,    0,
                                                 0, 0, 0, 0, 1, 0, 2, 0, 0xFF, 0xFF, 0xFF, 0xFF};
  const struct {
    const char* attributes;
    std::vector<std::uint8_t> payload;
    const char* saved;
  } cases[] = {
      {"paperSize=\"9\" orientation=\"landscape\" copies=\"0\"",
       {9, 0, 0, 0, 0x58, 2, 0, 0, 0x58, 2, 0, 0, 0, 0, 0, 0, 1, 0, 1, 0, 0xFF, 0xFF, 0xFF, 0xFF},
       "<pageSetup paperSize=\"9\" orientation=\"landscape\" copies=\"0\"/>"},
      {"usePrinterDefaults=\"0\"", no_defaults, kNoDefaults},
      {"paperSize=\"9\" orientation=\"landscape\" usePrinterDefaults=\"0\"", no_defaults, kNoDefaults},
      {"orientation=\"landscape\" usePrinterDefaults=\"0\" copies=\"2\"", no_defaults, kNoDefaults},
      {"orientation=\"landscape\" usePrinterDefaults=\"0\" horizontalDpi=\"300\" verticalDpi=\"300\"", no_defaults,
       kNoDefaults},
      {"orientation=\"landscape\" usePrinterDefaults=\"0\"", no_defaults, kNoDefaults},
      {"paperSize=\"0\" orientation=\"portrait\" usePrinterDefaults=\"0\" horizontalDpi=\"0\" verticalDpi=\"0\" "
       "copies=\"0\"",
       no_defaults, kNoDefaults},
  };
  for (const auto& c : cases) {
    SCOPED_TRACE(c.attributes);
    auto bin = chartsheet_records_from_xml(ChartsheetWithPageSetup(c.attributes), default_theme());
    ASSERT_TRUE(static_cast<bool>(bin)) << bin.error().message();
    EXPECT_EQ(bin.value().unconverted, 0U);
    const std::vector<std::uint8_t>& bytes = bin.value().bytes;
    EXPECT_NE(std::search(bytes.begin(), bytes.end(), c.payload.begin(), c.payload.end()), bytes.end());
    EXPECT_NE(RoundTrip(bin.value()).find(c.saved), std::string::npos);
  }
}

// Beside it Excel keeps the first page number, black and white and draft, and drops the printer settings link.
TEST(XlsbChartsheetPageSetup, NoPrinterDefaultsKeepsTheOtherAttributes) {
  const struct {
    const char* attributes;
    std::uint8_t first_page;
    std::uint8_t flags;
    const char* leading;
    const char* trailing;
  } cases[] = {
      {"blackAndWhite=\"1\"", 1U, 0x06U, "", " blackAndWhite=\"1\""},
      {"draft=\"1\"", 1U, 0x22U, "", " draft=\"1\""},
      {"firstPageNumber=\"3\" useFirstPageNumber=\"1\"", 3U, 0x12U, " firstPageNumber=\"3\"",
       " useFirstPageNumber=\"1\""},
      {"firstPageNumber=\"3\"", 3U, 0x02U, " firstPageNumber=\"3\"", ""},
      {"paperSize=\"9\" orientation=\"landscape\" blackAndWhite=\"1\" draft=\"1\" firstPageNumber=\"3\" "
       "useFirstPageNumber=\"1\"",
       3U, 0x36U, " firstPageNumber=\"3\"", " blackAndWhite=\"1\" draft=\"1\" useFirstPageNumber=\"1\""},
      {"xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"rId1\"", 1U, 0x02U, "",
       ""},
  };
  for (const auto& c : cases) {
    SCOPED_TRACE(c.attributes);
    auto bin = chartsheet_records_from_xml(
        ChartsheetWithPageSetup("usePrinterDefaults=\"0\" " + std::string(c.attributes)), default_theme());
    ASSERT_TRUE(static_cast<bool>(bin)) << bin.error().message();
    EXPECT_EQ(bin.value().unconverted, 0U);
    std::vector<std::uint8_t> payload(16U, 0U);
    payload.insert(payload.end(), {c.first_page, 0U, c.flags, 0U, 0xFFU, 0xFFU, 0xFFU, 0xFFU});
    const std::vector<std::uint8_t>& bytes = bin.value().bytes;
    EXPECT_NE(std::search(bytes.begin(), bytes.end(), payload.begin(), payload.end()), bytes.end());
    EXPECT_NE(RoundTrip(bin.value())
                  .find("<pageSetup paperSize=\"0\"" + std::string(c.leading) +
                        " orientation=\"portrait\" usePrinterDefaults=\"0\"" + c.trailing +
                        " horizontalDpi=\"0\" verticalDpi=\"0\" copies=\"0\"/>"),
              std::string::npos);
  }
}

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
