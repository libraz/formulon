//
// Unit tests for the `xl/workbook.bin` supporting-book decoder.

#include "io/xlsb/workbook_bin_reader.h"

#include <cstdint>
#include <limits>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "gtest/gtest.h"
#include "io/xlsb/protection_records.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_writer.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

constexpr std::uint16_t kBeginExternals = static_cast<std::uint16_t>(XlsbRecordType::BrtBeginExternals);
constexpr std::uint16_t kSupSelf = static_cast<std::uint16_t>(XlsbRecordType::BrtSupSelf);
constexpr std::uint16_t kSupBookSrc = static_cast<std::uint16_t>(XlsbRecordType::BrtSupBookSrc);
constexpr std::uint16_t kSupAddin = static_cast<std::uint16_t>(XlsbRecordType::BrtSupAddin);
constexpr std::uint16_t kSupAddinName = static_cast<std::uint16_t>(XlsbRecordType::BrtSupAddinName);
constexpr std::uint16_t kSupTabs = static_cast<std::uint16_t>(XlsbRecordType::BrtSupTabs);
constexpr std::uint16_t kExternSheet = static_cast<std::uint16_t>(XlsbRecordType::BrtExternSheet);

void AppendSupBookSource(std::vector<std::uint8_t>& body, std::string_view rel_id) {
  std::vector<std::uint8_t> payload;
  emit_xlwidestring(payload, rel_id);
  emit_record(body, kSupBookSrc, payload);
}

void AppendSupAddinName(std::vector<std::uint8_t>& body, std::string_view name) {
  std::vector<std::uint8_t> payload;
  emit_xlwidestring(payload, name);
  emit_record(body, kSupAddinName, payload);
}

std::vector<std::uint8_t> SupAddinBody() {
  std::vector<std::uint8_t> body;
  emit_record(body, kBeginExternals, std::vector<std::uint8_t>{});
  emit_record(body, kSupAddin, std::vector<std::uint8_t>{});
  return body;
}

TEST(XlsbWorkbookBinSupBooks, ListsSelfThenExternalBooks) {
  std::vector<std::uint8_t> body;
  emit_record(body, kBeginExternals, std::vector<std::uint8_t>{});
  emit_record(body, kSupSelf, std::vector<std::uint8_t>{});
  std::vector<std::uint8_t> payload;
  emit_xlwidestring(payload, "rId1");
  emit_record(body, kSupBookSrc, payload);

  auto books = DecodeSupBooks(body);
  ASSERT_TRUE(books.has_value());
  ASSERT_EQ(books.value().size(), 2U);
  EXPECT_EQ(books.value()[0].external_book, 0U);
  EXPECT_EQ(books.value()[1].external_book, 1U);
  EXPECT_EQ(books.value()[1].rel_id, "rId1");
}

TEST(XlsbWorkbookBinSupBooks, FramingErrorIsPropagated) {
  std::vector<std::uint8_t> body;
  emit_record(body, kBeginExternals, std::vector<std::uint8_t>{});
  emit_record(body, kSupSelf, std::vector<std::uint8_t>{});
  // A record header announcing 8 payload bytes with none following.
  body.push_back(static_cast<std::uint8_t>(kSupBookSrc & 0x7FU) | 0x80U);
  body.push_back(static_cast<std::uint8_t>(kSupBookSrc >> 7));
  body.push_back(8);

  auto books = DecodeSupBooks(body);
  ASSERT_FALSE(books.has_value());
  EXPECT_EQ(books.error().code, FormulonErrorCode::kIoXlsbRecordTruncated);
}

TEST(XlsbWorkbookBinSupBooks, DecodesAddinNameTableSeparately) {
  std::vector<std::uint8_t> body = SupAddinBody();
  AppendSupAddinName(body, "XLLFN");
  AppendSupAddinName(body, "XLLFN2");
  emit_record(body, static_cast<std::uint16_t>(XlsbRecordType::BrtEndExternals), std::vector<std::uint8_t>{});

  auto books = DecodeSupBooks(body);
  ASSERT_TRUE(books.has_value());
  ASSERT_EQ(books.value().size(), 1U);
  EXPECT_EQ(books.value()[0].external_book, 0U);
  ASSERT_NE(books.value()[0].addin_names, nullptr);
  EXPECT_EQ(*books.value()[0].addin_names, (std::vector<std::string>{"XLLFN", "XLLFN2"}));
}

TEST(XlsbWorkbookBinSupBooks, NamedAddinBeforePackageLinkDoesNotShiftLinkIndex) {
  std::vector<std::uint8_t> body = SupAddinBody();
  AppendSupAddinName(body, "XLLFN");
  AppendSupBookSource(body, "rId1");

  std::vector<std::uint8_t> xti_payload;
  emit_u32(xti_payload, 2U);
  emit_u32(xti_payload, 0U);  // Add-in book.
  emit_u32(xti_payload, 0xFFFFFFFEU);
  emit_u32(xti_payload, 0xFFFFFFFEU);
  emit_u32(xti_payload, 1U);  // Package link.
  emit_u32(xti_payload, 0U);
  emit_u32(xti_payload, 0U);
  emit_record(body, kExternSheet, xti_payload);
  emit_record(body, static_cast<std::uint16_t>(XlsbRecordType::BrtEndExternals), std::vector<std::uint8_t>{});

  auto books = DecodeSupBooks(body);
  ASSERT_TRUE(books.has_value());
  ASSERT_EQ(books.value().size(), 2U);
  EXPECT_EQ(books.value()[0].external_book, 0U);
  ASSERT_NE(books.value()[0].addin_names, nullptr);
  EXPECT_EQ(books.value()[1].external_book, 1U);
  EXPECT_EQ(books.value()[1].rel_id, "rId1");

  auto ranges = DecodeExternSheet(body, books.value());
  ASSERT_TRUE(ranges.has_value());
  ASSERT_EQ(ranges.value().size(), 2U);
  EXPECT_EQ(ranges.value()[0].itab_first, -2);
  EXPECT_EQ(ranges.value()[0].itab_last, -2);
  EXPECT_EQ(ranges.value()[0].external_book, std::numeric_limits<std::uint32_t>::max());
  ASSERT_NE(ranges.value()[0].addin_names, nullptr);
  EXPECT_EQ(*ranges.value()[0].addin_names, (std::vector<std::string>{"XLLFN"}));
  EXPECT_EQ(ranges.value()[1].external_book, 1U);
  EXPECT_EQ(ranges.value()[1].itab_first, 0);
  EXPECT_EQ(ranges.value()[1].itab_last, 0);
  EXPECT_EQ(ranges.value()[1].addin_names, nullptr);
}

TEST(XlsbWorkbookBinSupBooks, AddinWithPayloadRetainsUnresolvedExternalSlot) {
  std::vector<std::uint8_t> body;
  emit_record(body, kBeginExternals, std::vector<std::uint8_t>{});
  emit_record(body, kSupAddin, std::vector<std::uint8_t>{0U});
  AppendSupAddinName(body, "XLLFN");  // The adjacent name cannot repair a nonempty add-in payload.
  AppendSupBookSource(body, "rId1");

  auto books = DecodeSupBooks(body);
  ASSERT_TRUE(books.has_value());
  ASSERT_EQ(books.value().size(), 2U);
  EXPECT_EQ(books.value()[0].external_book, 1U);
  EXPECT_EQ(books.value()[0].addin_names, nullptr);
  EXPECT_EQ(books.value()[1].external_book, 2U);
}

TEST(XlsbWorkbookBinSupBooks, AddinWithoutAdjacentNameRetainsUnresolvedExternalSlot) {
  std::vector<std::uint8_t> body = SupAddinBody();
  std::vector<std::uint8_t> tabs;
  emit_u32(tabs, 0U);
  emit_record(body, kSupTabs, tabs);
  AppendSupAddinName(body, "XLLFN");  // A later 361 record does not attach to the add-in.
  AppendSupBookSource(body, "rId1");

  auto books = DecodeSupBooks(body);
  ASSERT_TRUE(books.has_value());
  ASSERT_EQ(books.value().size(), 2U);
  EXPECT_EQ(books.value()[0].external_book, 1U);
  EXPECT_EQ(books.value()[0].addin_names, nullptr);
  EXPECT_EQ(books.value()[1].external_book, 2U);
}

TEST(XlsbWorkbookBinSupBooks, AddinWithoutAnyNameRecordRetainsUnresolvedExternalSlot) {
  std::vector<std::uint8_t> body = SupAddinBody();
  AppendSupBookSource(body, "rId1");

  auto books = DecodeSupBooks(body);
  ASSERT_TRUE(books.has_value());
  ASSERT_EQ(books.value().size(), 2U);
  EXPECT_EQ(books.value()[0].external_book, 1U);
  EXPECT_EQ(books.value()[0].addin_names, nullptr);
  EXPECT_EQ(books.value()[1].external_book, 2U);
}

TEST(XlsbWorkbookBinSupBooks, MalformedAddinNameAfterValidNameRetainsPlaceholder) {
  std::vector<std::uint8_t> body = SupAddinBody();
  AppendSupAddinName(body, "XLLFN");
  emit_record(body, kSupAddinName, std::vector<std::uint8_t>{1U, 0U});  // Truncated XLWideString length.
  AppendSupBookSource(body, "rId1");

  auto books = DecodeSupBooks(body);
  ASSERT_TRUE(books.has_value());
  ASSERT_EQ(books.value().size(), 2U);
  EXPECT_EQ(books.value()[0].external_book, 1U);
  EXPECT_EQ(books.value()[0].addin_names, nullptr);
  EXPECT_EQ(books.value()[1].external_book, 2U);
}

TEST(XlsbWorkbookBinSupBooks, EmptyAddinNameRetainsPlaceholder) {
  std::vector<std::uint8_t> body = SupAddinBody();
  AppendSupAddinName(body, "");
  AppendSupBookSource(body, "rId1");

  auto books = DecodeSupBooks(body);
  ASSERT_TRUE(books.has_value());
  ASSERT_EQ(books.value().size(), 2U);
  EXPECT_EQ(books.value()[0].external_book, 1U);
  EXPECT_EQ(books.value()[0].addin_names, nullptr);
  EXPECT_EQ(books.value()[1].external_book, 2U);
}

TEST(XlsbWorkbookBinSupBooks, AddinNameThatIsNotOneFunctionNameRetainsPlaceholder) {
  for (const std::string_view name : {"F(1)+G", "a b"}) {
    std::vector<std::uint8_t> body = SupAddinBody();
    AppendSupAddinName(body, "XLLFN");
    AppendSupAddinName(body, name);
    AppendSupBookSource(body, "rId1");

    auto books = DecodeSupBooks(body);
    ASSERT_TRUE(books.has_value()) << name;
    ASSERT_EQ(books.value().size(), 2U) << name;
    EXPECT_NE(books.value()[0].external_book, 0U) << name;
    EXPECT_EQ(books.value()[0].addin_names, nullptr) << name;
    EXPECT_EQ(books.value()[1].external_book, 2U) << name;
  }
}

TEST(XlsbWorkbookBinSupBooks, AddinNameWithTrailingBytesRetainsPlaceholder) {
  std::vector<std::uint8_t> body = SupAddinBody();
  std::vector<std::uint8_t> name_payload;
  emit_xlwidestring(name_payload, "XLLFN");
  name_payload.push_back(0U);
  emit_record(body, kSupAddinName, name_payload);
  AppendSupBookSource(body, "rId1");

  auto books = DecodeSupBooks(body);
  ASSERT_TRUE(books.has_value());
  ASSERT_EQ(books.value().size(), 2U);
  EXPECT_EQ(books.value()[0].external_book, 1U);
  EXPECT_EQ(books.value()[0].addin_names, nullptr);
  EXPECT_EQ(books.value()[1].external_book, 2U);
}

TEST(XlsbWorkbookBinSupBooks, AddinNameRecordOutsideAddinIsIgnored) {
  std::vector<std::uint8_t> body;
  emit_record(body, kBeginExternals, std::vector<std::uint8_t>{});
  AppendSupAddinName(body, "XLLFN");
  AppendSupBookSource(body, "rId1");

  auto books = DecodeSupBooks(body);
  ASSERT_TRUE(books.has_value());
  ASSERT_EQ(books.value().size(), 1U);
  EXPECT_EQ(books.value()[0].external_book, 1U);
  EXPECT_EQ(books.value()[0].rel_id, "rId1");
  EXPECT_EQ(books.value()[0].addin_names, nullptr);
}

/// A workbook.bin stream of `record` followed by one sheet bundle.
std::vector<std::uint8_t> WorkbookBinWith(std::uint16_t record, const std::vector<std::uint8_t>& payload) {
  std::vector<std::uint8_t> body;
  emit_record(body, record, payload);
  std::vector<std::uint8_t> bundle;
  emit_u32(bundle, 0U);
  emit_u32(bundle, 1U);
  emit_xlnullablewidestring(bundle, "rId1");
  emit_xlwidestring(bundle, "Sheet1");
  emit_record(body, static_cast<std::uint16_t>(XlsbRecordType::BrtBundleSh), bundle);
  return body;
}

/// Appends an IsoPasswordData with a three-byte hash and salt.
void AppendIsoPassword(std::vector<std::uint8_t>& dst, std::optional<std::string_view> algorithm) {
  for (int blob = 0; blob < 2; ++blob) {
    emit_u32(dst, 3U);
    dst.insert(dst.end(), {1U, 2U, 3U});
  }
  emit_xlnullablewidestring(dst, algorithm);
}

TEST(XlsbWorkbookBinProtection, LoneIsoIsDroppedAndCounted) {
  std::vector<std::uint8_t> book;
  emit_u32(book, 100000U);
  emit_u32(book, 0U);
  emit_u16(book, 1U);  // lockStructure
  AppendIsoPassword(book, "SHA-512");
  AppendIsoPassword(book, std::nullopt);
  std::vector<std::uint8_t> sharing;
  emit_u32(sharing, 100000U);
  emit_u16(sharing, 1U);  // readOnlyRecommended
  emit_xlnullablewidestring(sharing, "user");
  AppendIsoPassword(sharing, "SHA-512");
  const std::vector<std::pair<std::uint16_t, std::vector<std::uint8_t>>> cases = {
      {kBrtBookProtectionIso, book}, {kBrtFileSharingIso, sharing}, {kBrtBookProtectionIso, {0U, 0U}}};
  for (const auto& [type, payload] : cases) {
    SCOPED_TRACE(type);
    auto info = DecodeWorkbookBin(WorkbookBinWith(type, payload));
    ASSERT_TRUE(info.has_value());
    EXPECT_EQ(info.value().skipped_feature_count, 1U);
    EXPECT_TRUE(info.value().protection_xml.empty());
    EXPECT_TRUE(info.value().file_sharing_xml.empty());
  }
}

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
