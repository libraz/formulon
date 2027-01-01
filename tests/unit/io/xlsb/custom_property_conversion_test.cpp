//
// A sheet's custom properties across formats: the `<customProperties>` element of an Excel-saved book against the
// record Mac Excel 365 saves for it, with the relationship and the part it names.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <string>
#include <utility>
#include <vector>

#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/custom_property_records.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_ids.h"
#include "io/xlsb/record_writer.h"
#include "io/xlsb/writer.h"
#include "sheet.h"
#include "sheet_passthrough.h"
#include "support/roundtrip_symmetry.h"
#include "workbook.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon::io::xlsb {
namespace {

using Bytes = std::vector<std::uint8_t>;

Bytes PropertyRecord(const std::string& name, const std::string& id) {
  Bytes payload;
  emit_xlwidestring(payload, name);
  emit_xlwidestring(payload, id);
  Bytes out;
  emit_record(out, kBrtBigName, payload);
  return out;
}

WorksheetRawExtensions ChildOf(const std::string& xml) {
  WorksheetRawExtensions children;
  replace_raw_child(children, "customProperties", std::string(xml));
  return children;
}

TEST(XlsbCustomProperties, ElementIsOneRecordPerProperty) {
  const WorksheetRawExtensions children = ChildOf(
      "<customProperties><customPr name=\"a&amp;b\" r:id=\"rId1\"/><customPr name=\"c\" r:id=\"rId2\"/>"
      "</customProperties>");
  Bytes expected = PropertyRecord("a&b", "rId1");
  const Bytes second = PropertyRecord("c", "rId2");
  expected.insert(expected.end(), second.begin(), second.end());
  Bytes tail;
  splice_custom_properties(tail, children);
  EXPECT_EQ(tail, expected);
  EXPECT_EQ(unwritten_custom_properties(children), 0U);

  std::vector<std::string> decoded;
  for (const FramedRecord& rec : split_records(tail)) {
    auto property = decode_custom_property(rec.payload);
    ASSERT_TRUE(property.has_value());
    decoded.push_back(*property);
  }
  WorksheetRawExtensions back;
  write_custom_properties(back, decoded);
  ASSERT_EQ(back.size(), 1U);
  EXPECT_EQ(back[0].xml, children[0].xml);
}

// The records stand after the print records and ahead of the cell watches.
TEST(XlsbCustomProperties, RecordsFollowThePrintRecords) {
  Bytes tail;
  emit_record(tail, kBrtMargins, ByteSpan{});
  emit_record(tail, kBrtPageSetup, ByteSpan{});
  emit_record(tail, kBrtBeginCellWatches, ByteSpan{});
  emit_record(tail, kBrtEndCellWatches, ByteSpan{});
  splice_custom_properties(tail, ChildOf("<customProperties><customPr name=\"n\" r:id=\"rId1\"/></customProperties>"));
  std::vector<std::uint16_t> types;
  for (const FramedRecord& rec : split_records(tail)) {
    types.push_back(rec.type);
  }
  EXPECT_EQ(types, (std::vector<std::uint16_t>{kBrtMargins, kBrtPageSetup, kBrtBigName, kBrtBeginCellWatches,
                                               kBrtEndCellWatches}));
}

TEST(XlsbCustomProperties, WhatTheRecordCannotHoldIsCounted) {
  for (const char* xml : {"<customProperties><customPr name=\"n\"/></customProperties>",
                          "<customProperties><customPr r:id=\"rId1\"/></customProperties>",
                          "<customProperties><customPr name=\"n\" r:id=\"rId1\" other=\"1\"/></customProperties>",
                          "<customProperties><other/></customProperties>", "<customProperties"}) {
    Bytes tail;
    splice_custom_properties(tail, ChildOf(xml));
    EXPECT_TRUE(tail.empty()) << xml;
    EXPECT_EQ(unwritten_custom_properties(ChildOf(xml)), 1U) << xml;
  }
}

TEST(XlsbCustomProperties, PayloadOfAnotherShapeIsNotDecoded) {
  Bytes payload;
  emit_xlwidestring(payload, "n");
  EXPECT_FALSE(decode_custom_property(test::span_of(payload)).has_value());
  emit_xlwidestring(payload, "rId1");
  EXPECT_TRUE(decode_custom_property(test::span_of(payload)).has_value());
  payload.push_back(0U);
  EXPECT_FALSE(decode_custom_property(test::span_of(payload)).has_value());
}

// Every sheet of the book has one property, whose value part is named by a relationship of the sheet.
TEST(XlsbCustomProperties, ExcelBookKeepsThemThroughBothFormats) {
  const Bytes source = test::read_file_bytes(std::string(FORMULON_FIXTURES_DIR) +
                                             "/../oracle/external/ironcalc/fixtures/calc_tests/TEXT/UNICODE.xlsx");
  ASSERT_FALSE(source.empty());
  auto loaded = read_ooxml(test::span_of(source));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  auto xlsb = write_xlsb_with_result(loaded.value().workbook);
  ASSERT_TRUE(static_cast<bool>(xlsb)) << xlsb.error().message();
  auto reread = read_xlsb(test::span_of(xlsb.value().bytes));
  ASSERT_TRUE(static_cast<bool>(reread)) << reread.error().message();
  auto xlsx = write_ooxml(reread.value().workbook);
  ASSERT_TRUE(static_cast<bool>(xlsx)) << xlsx.error().message();

  const std::size_t sheets = loaded.value().workbook.sheet_count();
  ASSERT_GT(sheets, 1U);
  for (std::size_t i = 1U; i <= sheets; ++i) {
    const std::string number = std::to_string(i);
    std::string bin;
    ASSERT_TRUE(test::extract_part(test::span_of(xlsb.value().bytes), "xl/worksheets/sheet" + number + ".bin", &bin));
    const Bytes records(bin.begin(), bin.end());
    const std::vector<FramedRecord> framed = split_records(records);
    EXPECT_EQ(
        std::count_if(framed.begin(), framed.end(), [](const FramedRecord& rec) { return rec.type == kBrtBigName; }), 1)
        << number;
    std::string rels;
    ASSERT_TRUE(test::extract_part(test::span_of(xlsb.value().bytes),
                                   "xl/worksheets/_rels/sheet" + number + ".bin.rels", &rels));
    EXPECT_NE(rels.find("../customProperty" + number + ".bin"), std::string::npos) << rels;

    std::string xml;
    ASSERT_TRUE(test::extract_part(test::span_of(xlsx.value()), "xl/worksheets/sheet" + number + ".xml", &xml));
    EXPECT_NE(xml.find("<customProperties><customPr name=\"OrphanNamesChecked\" r:id=\""), std::string::npos) << xml;
    std::string before;
    std::string after;
    const std::string part = "xl/customProperty" + number + ".bin";
    ASSERT_TRUE(test::extract_part(test::span_of(source), part, &before));
    ASSERT_TRUE(test::extract_part(test::span_of(xlsx.value()), part, &after));
    EXPECT_EQ(after, before);
  }
}

}  // namespace
}  // namespace formulon::io::xlsb
