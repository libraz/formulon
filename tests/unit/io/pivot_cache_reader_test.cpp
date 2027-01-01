//
// Unit tests for `formulon::io::read_pivot_cache_definition` and
// `formulon::io::read_pivot_cache_records`. Each test feeds a hand-rolled
// OOXML byte vector into the reader and asserts the populated
// `pivot::PivotCache` shape; the workbook integration (rels resolution,
// xlsx fixture loading) is covered separately.

#include "io/pivot_cache_reader.h"

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "gtest/gtest.h"
#include "io/pivot_cache_writer.h"
#include "pivot/pivot_cache.h"
#include "pivot/record_access.h"
#include "utils/error.h"
#include "value.h"

namespace formulon::io {
namespace {

std::vector<std::uint8_t> Bytes(std::string_view xml) {
  return std::vector<std::uint8_t>(xml.begin(), xml.end());
}

constexpr std::string_view kXmlDecl = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n";
constexpr std::string_view kPivotNs = " xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"";

// ---------------------------------------------------------------------------
// Definition: happy paths
// ---------------------------------------------------------------------------

TEST(PivotCacheReader, DefinitionMinimalSingleField) {
  std::string xml(kXmlDecl);
  xml.append("<pivotCacheDefinition").append(kPivotNs).append(">");
  xml.append("  <cacheSource type=\"worksheet\"/>");
  xml.append("  <cacheFields count=\"1\">");
  xml.append("    <cacheField name=\"Region\">");
  xml.append("      <sharedItems count=\"3\">");
  xml.append("        <s v=\"East\"/>");
  xml.append("        <n v=\"42\"/>");
  xml.append("        <m/>");
  xml.append("      </sharedItems>");
  xml.append("    </cacheField>");
  xml.append("  </cacheFields>");
  xml.append("</pivotCacheDefinition>");

  auto cache_or = read_pivot_cache_definition(Bytes(xml));
  ASSERT_TRUE(static_cast<bool>(cache_or)) << "read failed: " << cache_or.error().message();
  const pivot::PivotCache& cache = cache_or.value();
  ASSERT_EQ(cache.fields().size(), 1U);
  EXPECT_EQ(cache.fields()[0].name, "Region");
  ASSERT_EQ(cache.fields()[0].shared_items.size(), 3U);
  EXPECT_TRUE(cache.fields()[0].shared_items[0].is_text());
  EXPECT_EQ(cache.fields()[0].shared_items[0].as_text(), "East");
  EXPECT_TRUE(cache.fields()[0].shared_items[1].is_number());
  EXPECT_EQ(cache.fields()[0].shared_items[1].as_number(), 42.0);
  EXPECT_TRUE(cache.fields()[0].shared_items[2].is_blank());
}

TEST(PivotCacheReader, DefinitionMultipleFieldsMixedTypes) {
  std::string xml(kXmlDecl);
  xml.append("<pivotCacheDefinition").append(kPivotNs).append(">");
  xml.append("  <cacheFields count=\"2\">");
  xml.append("    <cacheField name=\"Region\">");
  xml.append("      <sharedItems>");
  xml.append("        <s v=\"East\"/>");
  xml.append("        <s v=\"West\"/>");
  xml.append("      </sharedItems>");
  xml.append("    </cacheField>");
  xml.append("    <cacheField name=\"Qty\">");
  xml.append("      <sharedItems>");
  xml.append("        <n v=\"1.5\"/>");
  xml.append("        <n v=\"-2\"/>");
  xml.append("        <n v=\"0\"/>");
  xml.append("      </sharedItems>");
  xml.append("    </cacheField>");
  xml.append("  </cacheFields>");
  xml.append("</pivotCacheDefinition>");

  auto cache_or = read_pivot_cache_definition(Bytes(xml));
  ASSERT_TRUE(static_cast<bool>(cache_or));
  const pivot::PivotCache& cache = cache_or.value();
  ASSERT_EQ(cache.fields().size(), 2U);

  EXPECT_EQ(cache.fields()[0].name, "Region");
  ASSERT_EQ(cache.fields()[0].shared_items.size(), 2U);
  EXPECT_EQ(cache.fields()[0].shared_items[0].as_text(), "East");
  EXPECT_EQ(cache.fields()[0].shared_items[1].as_text(), "West");

  EXPECT_EQ(cache.fields()[1].name, "Qty");
  ASSERT_EQ(cache.fields()[1].shared_items.size(), 3U);
  EXPECT_EQ(cache.fields()[1].shared_items[0].as_number(), 1.5);
  EXPECT_EQ(cache.fields()[1].shared_items[1].as_number(), -2.0);
  EXPECT_EQ(cache.fields()[1].shared_items[2].as_number(), 0.0);
}

TEST(PivotCacheReader, DefinitionBooleanAndErrorSharedItems) {
  std::string xml(kXmlDecl);
  xml.append("<pivotCacheDefinition").append(kPivotNs).append(">");
  xml.append("  <cacheFields count=\"1\">");
  xml.append("    <cacheField name=\"Mixed\">");
  xml.append("      <sharedItems>");
  xml.append("        <b v=\"1\"/>");
  xml.append("        <b v=\"0\"/>");
  xml.append("        <e v=\"#DIV/0!\"/>");
  xml.append("        <e v=\"#N/A\"/>");
  xml.append("      </sharedItems>");
  xml.append("    </cacheField>");
  xml.append("  </cacheFields>");
  xml.append("</pivotCacheDefinition>");

  auto cache_or = read_pivot_cache_definition(Bytes(xml));
  ASSERT_TRUE(static_cast<bool>(cache_or));
  const pivot::PivotCache& cache = cache_or.value();
  ASSERT_EQ(cache.fields().size(), 1U);
  ASSERT_EQ(cache.fields()[0].shared_items.size(), 4U);
  EXPECT_TRUE(cache.fields()[0].shared_items[0].is_boolean());
  EXPECT_TRUE(cache.fields()[0].shared_items[0].as_boolean());
  EXPECT_TRUE(cache.fields()[0].shared_items[1].is_boolean());
  EXPECT_FALSE(cache.fields()[0].shared_items[1].as_boolean());
  EXPECT_TRUE(cache.fields()[0].shared_items[2].is_error());
  EXPECT_EQ(cache.fields()[0].shared_items[2].as_error(), ErrorCode::Div0);
  EXPECT_TRUE(cache.fields()[0].shared_items[3].is_error());
  EXPECT_EQ(cache.fields()[0].shared_items[3].as_error(), ErrorCode::NA);
}

TEST(PivotCacheReader, DefinitionRangeTypedFieldHasEmptySharedItems) {
  // `<sharedItems>` with `containsNumber="1"` and range attributes but
  // no per-item children describes a numeric range. The records part is
  // expected to carry inline `<n>` cells rather than `<x>` indices.
  std::string xml(kXmlDecl);
  xml.append("<pivotCacheDefinition").append(kPivotNs).append(">");
  xml.append("  <cacheFields count=\"1\">");
  xml.append("    <cacheField name=\"Sales\">");
  xml.append(
      "      <sharedItems containsString=\"0\" containsNumber=\"1\" containsInteger=\"1\" minValue=\"0\" "
      "maxValue=\"100\"/>");
  xml.append("    </cacheField>");
  xml.append("  </cacheFields>");
  xml.append("</pivotCacheDefinition>");

  auto cache_or = read_pivot_cache_definition(Bytes(xml));
  ASSERT_TRUE(static_cast<bool>(cache_or));
  const pivot::PivotCache& cache = cache_or.value();
  ASSERT_EQ(cache.fields().size(), 1U);
  EXPECT_EQ(cache.fields()[0].name, "Sales");
  EXPECT_TRUE(cache.fields()[0].shared_items.empty());
}

// ---------------------------------------------------------------------------
// Definition: error paths
// ---------------------------------------------------------------------------

TEST(PivotCacheReader, DefinitionMalformedRootIsContentTypeInvalid) {
  std::string xml(kXmlDecl);
  xml.append("<foo").append(kPivotNs).append("><cacheFields/></foo>");

  auto cache_or = read_pivot_cache_definition(Bytes(xml));
  ASSERT_FALSE(static_cast<bool>(cache_or));
  EXPECT_EQ(cache_or.error().code, FormulonErrorCode::kIoContentTypeInvalid);
}

TEST(PivotCacheReader, DefinitionMalformedXmlIsParseError) {
  std::string xml(kXmlDecl);
  xml.append("<pivotCacheDefinition").append(kPivotNs).append("><cacheFields");

  auto cache_or = read_pivot_cache_definition(Bytes(xml));
  ASSERT_FALSE(static_cast<bool>(cache_or));
  EXPECT_EQ(cache_or.error().code, FormulonErrorCode::kIoXmlParse);
}

TEST(PivotCacheReader, DefinitionExternalCacheSourceIsKeptAsRead) {
  std::string xml(kXmlDecl);
  xml.append("<pivotCacheDefinition").append(kPivotNs).append(">");
  xml.append("<cacheSource type=\"external\" connectionId=\"1\"/>");
  xml.append("<cacheFields count=\"1\"><cacheField name=\"Region\"><sharedItems/></cacheField></cacheFields>");
  xml.append("</pivotCacheDefinition>");

  auto cache_or = read_pivot_cache_definition(Bytes(xml));
  ASSERT_TRUE(static_cast<bool>(cache_or)) << cache_or.error().message();
  const pivot::PivotCache& cache = cache_or.value();
  EXPECT_FALSE(cache.worksheet_source().present);
  ASSERT_EQ(cache.cache_source_attrs().size(), 2U);
  EXPECT_EQ(cache.cache_source_attrs()[0], (std::pair<std::string, std::string>{"type", "external"}));
  EXPECT_EQ(cache.cache_source_attrs()[1], (std::pair<std::string, std::string>{"connectionId", "1"}));
  ASSERT_EQ(cache.fields().size(), 1U);
  EXPECT_EQ(cache.fields()[0].name, "Region");

  const std::string written = write_pivot_cache_definition(cache);
  EXPECT_NE(written.find("<cacheSource type=\"external\" connectionId=\"1\"/>"), std::string::npos) << written;
}

TEST(PivotCacheReader, DefinitionUnparseableNumberIsCorruption) {
  std::string xml(kXmlDecl);
  xml.append("<pivotCacheDefinition").append(kPivotNs).append(">");
  xml.append("  <cacheFields count=\"1\">");
  xml.append("    <cacheField name=\"X\">");
  xml.append("      <sharedItems><n v=\"not-a-number\"/></sharedItems>");
  xml.append("    </cacheField>");
  xml.append("  </cacheFields>");
  xml.append("</pivotCacheDefinition>");

  auto cache_or = read_pivot_cache_definition(Bytes(xml));
  ASSERT_FALSE(static_cast<bool>(cache_or));
  EXPECT_EQ(cache_or.error().code, FormulonErrorCode::kIoSheetCorrupt);
}

// ---------------------------------------------------------------------------
// Records: happy paths
// ---------------------------------------------------------------------------

TEST(PivotCacheReader, RecordsIndexedLookupResolvesSharedItems) {
  // Two-field discrete cache with three rows of `<x v="N">` indices.
  std::string def_xml(kXmlDecl);
  def_xml.append("<pivotCacheDefinition").append(kPivotNs).append(">");
  def_xml.append("  <cacheFields count=\"2\">");
  def_xml.append("    <cacheField name=\"Region\">");
  def_xml.append("      <sharedItems><s v=\"East\"/><s v=\"West\"/></sharedItems>");
  def_xml.append("    </cacheField>");
  def_xml.append("    <cacheField name=\"Status\">");
  def_xml.append("      <sharedItems><s v=\"Open\"/><s v=\"Closed\"/></sharedItems>");
  def_xml.append("    </cacheField>");
  def_xml.append("  </cacheFields>");
  def_xml.append("</pivotCacheDefinition>");
  auto cache_or = read_pivot_cache_definition(Bytes(def_xml));
  ASSERT_TRUE(static_cast<bool>(cache_or));
  pivot::PivotCache cache = std::move(cache_or.value());

  std::string rec_xml(kXmlDecl);
  rec_xml.append("<pivotCacheRecords").append(kPivotNs).append(" count=\"3\">");
  rec_xml.append("  <r><x v=\"0\"/><x v=\"1\"/></r>");
  rec_xml.append("  <r><x v=\"1\"/><x v=\"0\"/></r>");
  rec_xml.append("  <r><x v=\"0\"/><x v=\"0\"/></r>");
  rec_xml.append("</pivotCacheRecords>");
  auto status = read_pivot_cache_records(Bytes(rec_xml), cache);
  ASSERT_TRUE(static_cast<bool>(status)) << "records read failed: " << status.error().message();

  ASSERT_EQ(cache.records().size(), 3U);
  ASSERT_EQ(cache.records()[0].cells.size(), 2U);

  // Shared-field cells store the raw shared_items index; the resolved value
  // comes from `pivot::cell_value`.
  EXPECT_TRUE(cache.records()[0].cells[0].is_number());
  EXPECT_EQ(cache.records()[0].cells[0].as_number(), 0.0);
  EXPECT_EQ(pivot::cell_value(cache, cache.records()[0], 0).as_text(), "East");
  EXPECT_EQ(pivot::cell_value(cache, cache.records()[0], 1).as_text(), "Closed");
  EXPECT_EQ(pivot::cell_value(cache, cache.records()[1], 0).as_text(), "West");
  EXPECT_EQ(pivot::cell_value(cache, cache.records()[1], 1).as_text(), "Open");
  EXPECT_EQ(pivot::cell_value(cache, cache.records()[2], 0).as_text(), "East");
  EXPECT_EQ(pivot::cell_value(cache, cache.records()[2], 1).as_text(), "Open");
}

TEST(PivotCacheReader, RecordsInlineNumericValues) {
  // Range-typed numeric field: shared_items is empty, records carry
  // inline `<n v="...">` cells.
  std::string def_xml(kXmlDecl);
  def_xml.append("<pivotCacheDefinition").append(kPivotNs).append(">");
  def_xml.append("  <cacheFields count=\"1\">");
  def_xml.append("    <cacheField name=\"Amount\">");
  def_xml.append("      <sharedItems containsNumber=\"1\" minValue=\"0\" maxValue=\"500\"/>");
  def_xml.append("    </cacheField>");
  def_xml.append("  </cacheFields>");
  def_xml.append("</pivotCacheDefinition>");
  auto cache_or = read_pivot_cache_definition(Bytes(def_xml));
  ASSERT_TRUE(static_cast<bool>(cache_or));
  pivot::PivotCache cache = std::move(cache_or.value());
  ASSERT_TRUE(cache.fields()[0].shared_items.empty());

  std::string rec_xml(kXmlDecl);
  rec_xml.append("<pivotCacheRecords").append(kPivotNs).append(" count=\"3\">");
  rec_xml.append("  <r><n v=\"100\"/></r>");
  rec_xml.append("  <r><n v=\"250.5\"/></r>");
  rec_xml.append("  <r><n v=\"0\"/></r>");
  rec_xml.append("</pivotCacheRecords>");
  auto status = read_pivot_cache_records(Bytes(rec_xml), cache);
  ASSERT_TRUE(static_cast<bool>(status));

  ASSERT_EQ(cache.records().size(), 3U);
  EXPECT_EQ(cache.records()[0].cells[0].as_number(), 100.0);
  EXPECT_EQ(cache.records()[1].cells[0].as_number(), 250.5);
  EXPECT_EQ(cache.records()[2].cells[0].as_number(), 0.0);
}

// ---------------------------------------------------------------------------
// Records: error / forgiving paths
// ---------------------------------------------------------------------------

// A cache of one field with shared items A and B, its records part one `<r>` per spelling.
pivot::PivotCache ReadIndexSpellings(const std::vector<std::string>& x_elements) {
  std::string def_xml(kXmlDecl);
  def_xml.append("<pivotCacheDefinition").append(kPivotNs).append(">");
  def_xml.append("<cacheFields count=\"1\"><cacheField name=\"R\">");
  def_xml.append("<sharedItems><s v=\"A\"/><s v=\"B\"/></sharedItems></cacheField></cacheFields>");
  def_xml.append("</pivotCacheDefinition>");
  auto cache_or = read_pivot_cache_definition(Bytes(def_xml));
  EXPECT_TRUE(static_cast<bool>(cache_or));
  pivot::PivotCache cache = std::move(cache_or.value());
  std::string rec_xml(kXmlDecl);
  rec_xml.append("<pivotCacheRecords").append(kPivotNs).append(">");
  for (const std::string& x : x_elements) {
    rec_xml.append("<r>").append(x).append("</r>");
  }
  rec_xml.append("</pivotCacheRecords>");
  const auto status = read_pivot_cache_records(Bytes(rec_xml), cache);
  EXPECT_TRUE(static_cast<bool>(status)) << (status ? "" : status.error().message());
  return cache;
}

TEST(PivotCacheReader, RecordsIndexPastSharedItemsIsKept) {
  const pivot::PivotCache cache = ReadIndexSpellings({"<x v=\"999\"/>"});
  ASSERT_EQ(cache.records().size(), 1U);
  const pivot::PivotCacheRecord& record = cache.records()[0];
  ASSERT_TRUE(record.cells[0].is_number());
  EXPECT_EQ(record.cells[0].as_number(), 999.0);
  EXPECT_TRUE(record.index_texts.empty());
  EXPECT_TRUE(pivot::cache_has_dangling_index(cache));
  EXPECT_FALSE(pivot::record_has_unreadable_index(record));
}

TEST(PivotCacheReader, RecordsIndexReadsAsUnsignedDigits) {
  const pivot::PivotCache cache = ReadIndexSpellings({"<x v=\"1\"/>", "<x v=\"01\"/>", "<x v=\"4294967295\"/>"});
  ASSERT_EQ(cache.records().size(), 3U);
  EXPECT_TRUE(cache.records()[0].index_texts.empty());
  ASSERT_EQ(cache.records()[1].index_texts.size(), 1U);
  EXPECT_EQ(cache.records()[1].index_texts[0].text, std::optional<std::string>("01"));
  EXPECT_EQ(cache.records()[1].index_texts[0].index, std::optional<std::uint32_t>(1U));
  EXPECT_EQ(pivot::cell_value(cache, cache.records()[1], 0).as_text(), "B");
  EXPECT_EQ(cache.records()[2].cells[0].as_number(), 4294967295.0);
  for (const pivot::PivotCacheRecord& record : cache.records()) {
    EXPECT_FALSE(pivot::record_has_unreadable_index(record));
  }
}

TEST(PivotCacheReader, RecordsIndexThatDoesNotReadLeavesTheRecordUnreadable) {
  const std::vector<std::string> spellings = {"+1", "-1",  " 1",  "1 ",  "1abc",      "abc",
                                              "",   "0x1", "1.5", "1e0", "4294967296"};
  std::vector<std::string> elements;
  for (const std::string& v : spellings) {
    elements.push_back("<x v=\"" + v + "\"/>");
  }
  elements.push_back("<x/>");
  const pivot::PivotCache cache = ReadIndexSpellings(elements);
  ASSERT_EQ(cache.records().size(), elements.size());
  for (std::size_t r = 0; r < elements.size(); ++r) {
    SCOPED_TRACE(elements[r]);
    const pivot::PivotCacheRecord& record = cache.records()[r];
    EXPECT_TRUE(record.cells[0].is_blank());
    EXPECT_TRUE(pivot::record_has_unreadable_index(record));
    ASSERT_EQ(record.index_texts.size(), 1U);
    EXPECT_FALSE(record.index_texts[0].index.has_value());
    if (r < spellings.size()) {
      EXPECT_EQ(record.index_texts[0].text, std::optional<std::string>(spellings[r]));
    } else {
      EXPECT_FALSE(record.index_texts[0].text.has_value());
    }
  }
  EXPECT_FALSE(pivot::cache_has_dangling_index(cache));
}

TEST(PivotCacheReader, RecordsMissingTrailingValuesPadWithBlank) {
  // Two fields, but the only `<r>` carries one child. The reader pads
  // the second cell with `Value::blank()` so consumers can index by
  // field index without bounds-checking.
  std::string def_xml(kXmlDecl);
  def_xml.append("<pivotCacheDefinition").append(kPivotNs).append(">");
  def_xml.append("  <cacheFields count=\"2\">");
  def_xml.append("    <cacheField name=\"A\">");
  def_xml.append("      <sharedItems><s v=\"x\"/><s v=\"y\"/></sharedItems>");
  def_xml.append("    </cacheField>");
  def_xml.append("    <cacheField name=\"B\">");
  def_xml.append("      <sharedItems><s v=\"u\"/></sharedItems>");
  def_xml.append("    </cacheField>");
  def_xml.append("  </cacheFields>");
  def_xml.append("</pivotCacheDefinition>");
  auto cache_or = read_pivot_cache_definition(Bytes(def_xml));
  ASSERT_TRUE(static_cast<bool>(cache_or));
  pivot::PivotCache cache = std::move(cache_or.value());

  std::string rec_xml(kXmlDecl);
  rec_xml.append("<pivotCacheRecords").append(kPivotNs).append(" count=\"1\">");
  rec_xml.append("  <r><x v=\"0\"/></r>");
  rec_xml.append("</pivotCacheRecords>");
  auto status = read_pivot_cache_records(Bytes(rec_xml), cache);
  ASSERT_TRUE(static_cast<bool>(status));

  ASSERT_EQ(cache.records().size(), 1U);
  ASSERT_EQ(cache.records()[0].cells.size(), 2U);
  // Field 0 is shared: cell holds index 0, resolving to "x".
  EXPECT_TRUE(cache.records()[0].cells[0].is_number());
  EXPECT_EQ(pivot::cell_value(cache, cache.records()[0], 0).as_text(), "x");
  // Field 1 was elided and padded with a blank.
  EXPECT_TRUE(cache.records()[0].cells[1].is_blank());
}

TEST(PivotCacheReader, RecordsPastTheSlotCeilingFailWithoutAllocating) {
  // Empty `<r/>` elements still cost one slot per field, so a records part
  // of them is charged by field count, not by its byte size.
  pivot::PivotCache cache;
  for (int i = 0; i < 64; ++i) {
    cache.mutable_fields().push_back(pivot::PivotCacheField{"F", {}});
  }
  std::string rec_xml(kXmlDecl);
  rec_xml.append("<pivotCacheRecords").append(kPivotNs).append(">");
  for (int i = 0; i < 100; ++i) {
    rec_xml.append("<r/>");
  }
  rec_xml.append("</pivotCacheRecords>");

  // 65 slots per record: 15 records fit under 1000, the 16th does not.
  auto status = read_pivot_cache_records(Bytes(rec_xml), cache, 1000U);
  ASSERT_FALSE(static_cast<bool>(status));
  EXPECT_EQ(status.error().code, FormulonErrorCode::kSecurityResourceLimit);
  EXPECT_EQ(cache.records().size(), 15U);

  pivot::PivotCache fits;
  for (int i = 0; i < 64; ++i) {
    fits.mutable_fields().push_back(pivot::PivotCacheField{"F", {}});
  }
  ASSERT_TRUE(static_cast<bool>(read_pivot_cache_records(Bytes(rec_xml), fits)));
  EXPECT_EQ(fits.records().size(), 100U);
}

TEST(PivotCacheReader, RecordsMalformedRootIsContentTypeInvalid) {
  pivot::PivotCache cache;  // empty cache is fine; root check fires first
  std::string xml(kXmlDecl);
  xml.append("<notRecords").append(kPivotNs).append("><r/></notRecords>");

  auto status = read_pivot_cache_records(Bytes(xml), cache);
  ASSERT_FALSE(static_cast<bool>(status));
  EXPECT_EQ(status.error().code, FormulonErrorCode::kIoContentTypeInvalid);
}

// ---------------------------------------------------------------------------
// Typed `<d>` (ISO date) items: must consume a field slot and resolve to a
// serial so they do not desync every subsequent column by one.
// ---------------------------------------------------------------------------

TEST(PivotCacheReader, DefinitionDateSharedItemResolvesToSerial) {
  std::string xml(kXmlDecl);
  xml.append("<pivotCacheDefinition").append(kPivotNs).append(">");
  xml.append("  <cacheFields count=\"1\">");
  xml.append("    <cacheField name=\"OrderDate\">");
  xml.append("      <sharedItems containsDate=\"1\" count=\"1\">");
  xml.append("        <d v=\"1976-11-22T00:00:00\"/>");
  xml.append("      </sharedItems>");
  xml.append("    </cacheField>");
  xml.append("  </cacheFields>");
  xml.append("</pivotCacheDefinition>");

  auto cache_or = read_pivot_cache_definition(Bytes(xml));
  ASSERT_TRUE(static_cast<bool>(cache_or)) << cache_or.error().message();
  const pivot::PivotCache& cache = cache_or.value();
  ASSERT_EQ(cache.fields().size(), 1U);
  ASSERT_EQ(cache.fields()[0].shared_items.size(), 1U);
  ASSERT_TRUE(cache.fields()[0].shared_items[0].is_number());
  EXPECT_EQ(cache.fields()[0].shared_items[0].as_number(), 28086.0);
}

TEST(PivotCacheReader, RecordsDateItemConsumesFieldSlotKeepingAlignment) {
  // Three inline-typed fields: a date, a number, and a string. If the
  // `<d>` cell failed to advance the field index, the number and string
  // would land in the wrong columns (the desync bug). Assert each value
  // lands in its declared field.
  std::string def_xml(kXmlDecl);
  def_xml.append("<pivotCacheDefinition").append(kPivotNs).append(">");
  def_xml.append("  <cacheFields count=\"3\">");
  def_xml.append("    <cacheField name=\"Date\"><sharedItems containsDate=\"1\"/></cacheField>");
  def_xml.append("    <cacheField name=\"Amount\"><sharedItems containsNumber=\"1\"/></cacheField>");
  def_xml.append("    <cacheField name=\"Region\"><sharedItems containsString=\"1\"/></cacheField>");
  def_xml.append("  </cacheFields>");
  def_xml.append("</pivotCacheDefinition>");
  auto cache_or = read_pivot_cache_definition(Bytes(def_xml));
  ASSERT_TRUE(static_cast<bool>(cache_or));
  pivot::PivotCache cache = std::move(cache_or.value());

  std::string rec_xml(kXmlDecl);
  rec_xml.append("<pivotCacheRecords").append(kPivotNs).append(" count=\"1\">");
  rec_xml.append("  <r><d v=\"2024-03-15T00:00:00\"/><n v=\"250.5\"/><s v=\"East\"/></r>");
  rec_xml.append("</pivotCacheRecords>");
  auto status = read_pivot_cache_records(Bytes(rec_xml), cache);
  ASSERT_TRUE(static_cast<bool>(status)) << status.error().message();

  ASSERT_EQ(cache.records().size(), 1U);
  const pivot::PivotCacheRecord& r = cache.records()[0];
  ASSERT_EQ(r.cells.size(), 3U);
  ASSERT_TRUE(r.cells[0].is_number());
  EXPECT_EQ(r.cells[0].as_number(), 45366.0);  // date column
  ASSERT_TRUE(r.cells[1].is_number());
  EXPECT_EQ(r.cells[1].as_number(), 250.5);  // amount column
  ASSERT_TRUE(r.cells[2].is_text());
  EXPECT_EQ(r.cells[2].as_text(), "East");  // region column
}

// ---------------------------------------------------------------------------
// cacheSource <worksheetSource> + <sharedItems> range hints round trip.
// ---------------------------------------------------------------------------

TEST(PivotCacheReader, UnmodelledCacheContentSurvivesRoundTrip) {
  std::string xml(kXmlDecl);
  xml.append("<pivotCacheDefinition").append(kPivotNs).append(" pivotCacheId=\"7\">");
  xml.append("<cacheSource type=\"consolidation\"><consolidation autoPage=\"0\"/></cacheSource>");
  xml.append("<cacheFields count=\"2\">");
  xml.append("<cacheField name=\"Amt\" numFmtId=\"14\"><sharedItems longText=\"1\"/></cacheField>");
  xml.append("<cacheField name=\"Dbl\" numFmtId=\"0\" formula=\"Amt*2\" databaseField=\"0\">");
  xml.append("<sharedItems containsNumber=\"1\"/><mpMap v=\"1\"/></cacheField>");
  xml.append("</cacheFields>");
  xml.append("<calculatedItems count=\"1\"><calculatedItem formula=\"1\"/></calculatedItems>");
  xml.append("<extLst><ext uri=\"{725AE2AE-9491-48be-B2B4-4EB974FC3084}\"/></extLst>");
  xml.append("</pivotCacheDefinition>");

  auto cache_or = read_pivot_cache_definition(Bytes(xml));
  ASSERT_TRUE(static_cast<bool>(cache_or)) << cache_or.error().message();
  const std::string out = write_pivot_cache_definition(cache_or.value());
  for (const char* kept :
       {"pivotCacheId=\"7\"", "<cacheSource type=\"consolidation\"><consolidation autoPage=\"0\"/></cacheSource>",
        "<cacheField name=\"Amt\" numFmtId=\"14\">", "longText=\"1\"", "formula=\"Amt*2\"",
        "<mpMap v=\"1\"/></cacheField>",
        "</cacheFields><calculatedItems count=\"1\"><calculatedItem formula=\"1\"/></calculatedItems><extLst>"}) {
    EXPECT_NE(out.find(kept), std::string::npos) << kept << "\n" << out;
  }
  // Re-reading the written part keeps the same content.
  auto again = read_pivot_cache_definition(Bytes(out));
  ASSERT_TRUE(static_cast<bool>(again));
  EXPECT_EQ(write_pivot_cache_definition(again.value()), out);
}

TEST(PivotCacheReader, WorksheetSourceAndSharedItemsHintsSurviveRoundTrip) {
  std::string xml(kXmlDecl);
  xml.append("<pivotCacheDefinition").append(kPivotNs).append(">");
  xml.append("  <cacheSource type=\"worksheet\">");
  xml.append("    <worksheetSource ref=\"$A$1:$C$9\" sheet=\"Data\"/>");
  xml.append("  </cacheSource>");
  xml.append("  <cacheFields count=\"1\">");
  xml.append("    <cacheField name=\"Amount\">");
  xml.append("      <sharedItems containsNumber=\"1\" containsInteger=\"1\" minValue=\"10\" maxValue=\"500\"/>");
  xml.append("    </cacheField>");
  xml.append("  </cacheFields>");
  xml.append("</pivotCacheDefinition>");

  auto cache_or = read_pivot_cache_definition(Bytes(xml));
  ASSERT_TRUE(static_cast<bool>(cache_or)) << cache_or.error().message();
  const pivot::PivotCache& cache = cache_or.value();

  // Read-side assertions.
  ASSERT_TRUE(cache.worksheet_source().present);
  EXPECT_EQ(cache.worksheet_source().ref, "$A$1:$C$9");
  EXPECT_EQ(cache.worksheet_source().sheet, "Data");
  ASSERT_EQ(cache.fields().size(), 1U);
  const pivot::SharedItemsHints& h = cache.fields()[0].shared_items_hints;
  EXPECT_TRUE(h.present);
  EXPECT_TRUE(h.contains_number);
  EXPECT_TRUE(h.contains_integer);
  ASSERT_TRUE(h.has_min_value);
  ASSERT_TRUE(h.has_max_value);
  EXPECT_EQ(h.min_value, "10");
  EXPECT_EQ(h.max_value, "500");

  // Write -> read again: the attributes must survive verbatim.
  const std::string def_xml = write_pivot_cache_definition(cache);
  auto reparsed_or = read_pivot_cache_definition(Bytes(def_xml));
  ASSERT_TRUE(static_cast<bool>(reparsed_or)) << reparsed_or.error().message();
  const pivot::PivotCache& reparsed = reparsed_or.value();
  ASSERT_TRUE(reparsed.worksheet_source().present);
  EXPECT_EQ(reparsed.worksheet_source().ref, "$A$1:$C$9");
  EXPECT_EQ(reparsed.worksheet_source().sheet, "Data");
  ASSERT_EQ(reparsed.fields().size(), 1U);
  const pivot::SharedItemsHints& h2 = reparsed.fields()[0].shared_items_hints;
  EXPECT_TRUE(h2.contains_number);
  EXPECT_TRUE(h2.contains_integer);
  ASSERT_TRUE(h2.has_min_value);
  ASSERT_TRUE(h2.has_max_value);
  EXPECT_EQ(h2.min_value, "10");
  EXPECT_EQ(h2.max_value, "500");
}

// ---------------------------------------------------------------------------
// Calculated fields / items and cache options
// ---------------------------------------------------------------------------

std::string CacheXml(std::string_view root_attrs, std::string_view fields, std::string_view trailing) {
  std::string xml(kXmlDecl);
  xml.append("<pivotCacheDefinition").append(kPivotNs).append(root_attrs).append(">");
  xml.append("<cacheSource type=\"worksheet\"><worksheetSource ref=\"A1:D6\" sheet=\"Sheet1\"/></cacheSource>");
  xml.append("<cacheFields count=\"2\">").append(fields).append("</cacheFields>");
  xml.append(trailing).append("</pivotCacheDefinition>");
  return xml;
}

constexpr std::string_view kCalcItemFields =
    "<cacheField name=\"Region\" numFmtId=\"0\"><sharedItems count=\"4\"><s v=\"East\"/><s v=\"North\"/>"
    "<s v=\"South\"/><s v=\"X\" f=\"1\"/></sharedItems></cacheField>"
    "<cacheField name=\"Amt\" numFmtId=\"0\"><sharedItems containsSemiMixedTypes=\"0\" containsString=\"0\" "
    "containsNumber=\"1\" containsInteger=\"1\" minValue=\"20\" maxValue=\"200\"/></cacheField>";

TEST(PivotCacheCalculated, CalculatedFieldFormulaIsModelled) {
  const std::string xml =
      CacheXml("",
               "<cacheField name=\"Amt\" numFmtId=\"0\"><sharedItems containsNumber=\"1\"/></cacheField>"
               "<cacheField name=\"Price\" numFmtId=\"0\" formula=\"Amt/Qty\" databaseField=\"0\"/>",
               "");
  auto cache_or = read_pivot_cache_definition(Bytes(xml));
  ASSERT_TRUE(static_cast<bool>(cache_or)) << cache_or.error().message();
  const pivot::PivotCacheField& calc = cache_or.value().fields()[1];
  ASSERT_TRUE(calc.formula.has_value());
  EXPECT_EQ(*calc.formula, "Amt/Qty");
  EXPECT_FALSE(calc.is_database_field);
  EXPECT_TRUE(calc.extra_attrs.empty());
  EXPECT_FALSE(cache_or.value().fields()[0].formula.has_value());
}

TEST(PivotCacheCalculated, CalculatedSharedItemFlagIsModelled) {
  auto cache_or = read_pivot_cache_definition(Bytes(CacheXml("", kCalcItemFields, "")));
  ASSERT_TRUE(static_cast<bool>(cache_or)) << cache_or.error().message();
  const pivot::PivotCacheField& region = cache_or.value().fields()[0];
  ASSERT_EQ(region.shared_items.size(), 4U);
  ASSERT_EQ(region.shared_item_is_calculated.size(), 4U);
  EXPECT_FALSE(region.shared_item_is_calculated[2]);
  EXPECT_TRUE(region.shared_item_is_calculated[3]);
}

TEST(PivotCacheCalculated, CalculatedItemsAreStructuredAndSplitTheTrailingChildren) {
  const std::string xml = CacheXml(
      "", kCalcItemFields,
      "<cacheHierarchies count=\"0\"/>"
      "<calculatedItems count=\"2\">"
      "<calculatedItem formula=\"Region[North]+Region[South]\"><pivotArea cacheIndex=\"1\" outline=\"0\" "
      "fieldPosition=\"0\"><references count=\"1\"><reference field=\"0\" count=\"1\"><x v=\"3\"/></reference>"
      "</references></pivotArea></calculatedItem>"
      "<calculatedItem field=\"0\" formula=\"Region[-1]\"><pivotArea dataOnly=\"0\" outline=\"0\"/></calculatedItem>"
      "</calculatedItems><extLst><ext uri=\"{u}\"/></extLst>");
  auto cache_or = read_pivot_cache_definition(Bytes(xml));
  ASSERT_TRUE(static_cast<bool>(cache_or)) << cache_or.error().message();
  const pivot::PivotCache& cache = cache_or.value();
  ASSERT_EQ(cache.calculated_items().size(), 2U);

  const pivot::PivotCalculatedItem& first = cache.calculated_items()[0];
  EXPECT_EQ(first.formula, "Region[North]+Region[South]");
  EXPECT_EQ(first.cache_field_index, 0U);
  EXPECT_FALSE(first.has_field_attr);
  EXPECT_EQ(first.area.cache_index, std::optional<bool>(true));
  EXPECT_EQ(first.area.outline, std::optional<bool>(false));
  EXPECT_EQ(first.area.field_position, std::optional<std::uint32_t>(0U));
  ASSERT_EQ(first.area.references.size(), 1U);
  EXPECT_EQ(first.area.references[0].field, std::optional<std::uint32_t>(0U));
  ASSERT_EQ(first.area.references[0].items.size(), 1U);
  EXPECT_EQ(first.area.references[0].items[0], 3U);

  const pivot::PivotCalculatedItem& second = cache.calculated_items()[1];
  EXPECT_TRUE(second.has_field_attr);
  EXPECT_FALSE(second.area.cache_index.has_value());
  ASSERT_EQ(second.area.extra_attrs.size(), 1U);
  EXPECT_EQ(second.area.extra_attrs[0].first, "dataOnly");

  EXPECT_EQ(cache.trailing_children_xml(), "<cacheHierarchies count=\"0\"/>");
  EXPECT_EQ(cache.trailing_children_after_calculated_xml(), "<extLst><ext uri=\"{u}\"/></extLst>");
}

TEST(PivotCacheOptions, SaveDataMissingItemsLimitAndRefreshOnLoadAreModelled) {
  auto cache_or = read_pivot_cache_definition(
      Bytes(CacheXml(" saveData=\"0\" missingItemsLimit=\"32500\" refreshOnLoad=\"1\" refreshedBy=\"x\"", "", "")));
  ASSERT_TRUE(static_cast<bool>(cache_or)) << cache_or.error().message();
  const pivot::PivotCache& cache = cache_or.value();
  EXPECT_FALSE(cache.save_data());
  EXPECT_EQ(cache.missing_items_limit(), std::optional<std::uint32_t>(32500U));
  EXPECT_TRUE(cache.refresh_on_load());
  ASSERT_EQ(cache.passthrough_attrs().size(), 1U);
  EXPECT_EQ(cache.passthrough_attrs()[0].first, "refreshedBy");
}

TEST(PivotCacheOptions, AbsentOptionsTakeTheSchemaDefaults) {
  auto cache_or = read_pivot_cache_definition(Bytes(CacheXml(" refreshedBy=\"x\"", "", "")));
  ASSERT_TRUE(static_cast<bool>(cache_or)) << cache_or.error().message();
  const pivot::PivotCache& cache = cache_or.value();
  EXPECT_TRUE(cache.save_data());
  EXPECT_FALSE(cache.missing_items_limit().has_value());
  EXPECT_FALSE(cache.refresh_on_load());
  EXPECT_FALSE(cache.refresh_on_load_attr().has_value());
}

TEST(PivotCacheOptions, MissingItemsLimitZeroIsDistinctFromAbsent) {
  auto cache_or = read_pivot_cache_definition(Bytes(CacheXml(" missingItemsLimit=\"0\"", "", "")));
  ASSERT_TRUE(static_cast<bool>(cache_or)) << cache_or.error().message();
  EXPECT_EQ(cache_or.value().missing_items_limit(), std::optional<std::uint32_t>(0U));
}

// ---------------------------------------------------------------------------
// `<d>` bodies in the workbook's date system
// ---------------------------------------------------------------------------

struct DateSpelling {
  const char* iso;
  double serial;
};

std::string DateItemsDefinition(const std::vector<DateSpelling>& spellings) {
  std::string xml(kXmlDecl);
  xml.append("<pivotCacheDefinition").append(kPivotNs).append("><cacheFields count=\"1\">");
  xml.append("<cacheField name=\"D\"><sharedItems count=\"").append(std::to_string(spellings.size())).append("\">");
  for (const DateSpelling& spelling : spellings) {
    xml.append("<d v=\"").append(spelling.iso).append("\"/>");
  }
  xml.append("</sharedItems></cacheField></cacheFields></pivotCacheDefinition>");
  return xml;
}

void ExpectDateItems(const std::vector<DateSpelling>& spellings, bool date1904) {
  auto cache_or = read_pivot_cache_definition(Bytes(DateItemsDefinition(spellings)), date1904);
  ASSERT_TRUE(static_cast<bool>(cache_or)) << cache_or.error().message();
  const pivot::PivotCacheField& field = cache_or.value().fields()[0];
  ASSERT_EQ(field.shared_items.size(), spellings.size());
  for (std::size_t i = 0; i < spellings.size(); ++i) {
    ASSERT_TRUE(field.shared_items[i].is_number()) << spellings[i].iso;
    EXPECT_EQ(field.shared_items[i].as_number(), spellings[i].serial) << spellings[i].iso << " date1904=" << date1904;
    EXPECT_TRUE(i < field.shared_item_is_date.size() && field.shared_item_is_date[i]) << spellings[i].iso;
  }
}

TEST(PivotCacheReader, DateItemsReadBackAsTheExcelSerialsIn1900System) {
  ExpectDateItems({{"1899-12-30T00:00:00", 0.0},
                   {"1899-12-30T12:00:00", 0.5},
                   {"1899-12-31T00:00:00", 1.0},
                   {"1900-02-27T00:00:00", 59.0},
                   {"1900-02-28T00:00:00", 60.0},
                   {"1900-03-01T00:00:00", 61.0},
                   {"2024-01-01T18:00:00", 45292.75}},
                  /*date1904=*/false);
}

TEST(PivotCacheReader, DateItemsReadBackAsTheExcelSerialsIn1904System) {
  ExpectDateItems({{"1904-01-01T00:00:00", 0.0},
                   {"1904-01-01T12:00:00", 0.5},
                   {"1904-01-02T00:00:00", 1.0},
                   {"2024-01-01T00:00:00", 43830.0}},
                  /*date1904=*/true);
}

TEST(PivotCacheReader, RecordAndGroupItemDatesFollowTheDateSystem) {
  std::string def(kXmlDecl);
  def.append("<pivotCacheDefinition").append(kPivotNs).append("><cacheFields count=\"2\">");
  def.append("<cacheField name=\"D\"><sharedItems containsDate=\"1\"/></cacheField>");
  def.append("<cacheField name=\"G\" databaseField=\"0\"><fieldGroup base=\"0\"><discretePr count=\"1\">");
  def.append("<x v=\"0\"/></discretePr><groupItems count=\"1\"><d v=\"1904-01-02T00:00:00\"/></groupItems>");
  def.append("</fieldGroup></cacheField></cacheFields></pivotCacheDefinition>");
  std::string rec(kXmlDecl);
  rec.append("<pivotCacheRecords").append(kPivotNs).append(" count=\"1\"><r><d v=\"2024-01-01T00:00:00\"/></r>");
  rec.append("</pivotCacheRecords>");

  auto cache_or = read_pivot_cache_definition(Bytes(def), /*date1904=*/true);
  ASSERT_TRUE(static_cast<bool>(cache_or)) << cache_or.error().message();
  pivot::PivotCache cache = std::move(cache_or.value());
  const pivot::FieldGroup& group = *cache.fields()[1].field_group;
  ASSERT_EQ(group.group_items.size(), 1U);
  EXPECT_EQ(group.group_items[0].as_number(), 1.0);
  EXPECT_EQ(group.group_item_is_date, (std::vector<bool>{true}));
  const auto status = read_pivot_cache_records(Bytes(rec), cache, kMaxPivotCacheRecordCells, /*date1904=*/true);
  ASSERT_TRUE(static_cast<bool>(status)) << status.error().message();
  EXPECT_EQ(cache.records()[0].cells[0].as_number(), 43830.0);
  EXPECT_EQ(cache.records()[0].cell_is_date, (std::vector<bool>{true, false}));
}

// ---------------------------------------------------------------------------
// Definition: a date period needs at least one usable bound
// ---------------------------------------------------------------------------

std::string DateGroupDefinition(std::string_view range_pr_attrs) {
  std::string xml(kXmlDecl);
  xml.append("<pivotCacheDefinition")
      .append(kPivotNs)
      .append("><cacheSource type=\"worksheet\"/><cacheFields count=\"2\">");
  xml.append(
      "<cacheField name=\"D\"><sharedItems containsSemiMixedTypes=\"0\" containsNonDate=\"0\" "
      "containsDate=\"1\" containsString=\"0\"/></cacheField>");
  xml.append("<cacheField name=\"M\" databaseField=\"0\"><fieldGroup base=\"0\"><rangePr groupBy=\"months\" ");
  xml.append(range_pr_attrs);
  xml.append(
      "/><groupItems count=\"1\"><s v=\"x\"/></groupItems></fieldGroup></cacheField></cacheFields>"
      "</pivotCacheDefinition>");
  return xml;
}

TEST(PivotCacheReader, DateGroupWithNoUsableBoundIsRefused) {
  for (const std::string_view attrs :
       {std::string_view{""}, std::string_view{"startDate=\"notadate\" endDate=\"2023-13-45T99:00:00\""},
        std::string_view{"autoStart=\"0\" autoEnd=\"0\""}}) {
    auto cache_or = read_pivot_cache_definition(Bytes(DateGroupDefinition(attrs)));
    ASSERT_FALSE(static_cast<bool>(cache_or)) << attrs;
    EXPECT_EQ(cache_or.error().code, FormulonErrorCode::kIoSheetCorrupt) << attrs;
    EXPECT_EQ(cache_or.error().message(), "date group has no usable bounds") << attrs;
  }
}

TEST(PivotCacheReader, DateGroupWithOneUsableBoundLoads) {
  for (const std::string_view attrs :
       {std::string_view{"startDate=\"2024-01-15T00:00:00\""}, std::string_view{"endDate=\"2024-07-23T00:00:00\""},
        std::string_view{"startDate=\"notadate\" endDate=\"2024-07-23T00:00:00\""}}) {
    auto cache_or = read_pivot_cache_definition(Bytes(DateGroupDefinition(attrs)));
    EXPECT_TRUE(static_cast<bool>(cache_or)) << attrs;
  }
}

// The shared items Excel 16.115 wrote for tests/fixtures/excel/pivot_aggregation/K4__average.xlsx after a refresh
// dropped two regions: `u="1"` marks the items kept although the source no longer holds them.
TEST(PivotCacheReader, DefinitionUnusedSharedItemsKeepTheirMark) {
  std::string xml(kXmlDecl);
  xml.append("<pivotCacheDefinition").append(kPivotNs).append(">");
  xml.append("<cacheSource type=\"worksheet\"/><cacheFields count=\"1\"><cacheField name=\"Region\">");
  xml.append("<sharedItems containsBlank=\"1\" count=\"5\"><s v=\"N\"/><s v=\"S\"/><s v=\"North\" u=\"1\"/>");
  xml.append("<m u=\"1\"/><s v=\"South\" u=\"1\"/></sharedItems></cacheField></cacheFields></pivotCacheDefinition>");

  auto cache_or = read_pivot_cache_definition(Bytes(xml));
  ASSERT_TRUE(static_cast<bool>(cache_or)) << "read failed: " << cache_or.error().message();
  const pivot::PivotCacheField& field = cache_or.value().fields()[0];
  ASSERT_EQ(field.shared_items.size(), 5U);
  EXPECT_EQ(field.shared_item_is_missing, (std::vector<bool>{false, false, true, true, true}));
  const std::string written = write_pivot_cache_definition(cache_or.value());
  EXPECT_NE(written.find("<s v=\"North\" u=\"1\"/>"), std::string::npos) << written;
  EXPECT_NE(written.find("<m u=\"1\"/>"), std::string::npos) << written;
  EXPECT_NE(written.find("<s v=\"South\" u=\"1\"/>"), std::string::npos) << written;
  EXPECT_NE(written.find("<s v=\"N\"/>"), std::string::npos) << written;
}

}  // namespace
}  // namespace formulon::io
