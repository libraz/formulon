//
// A sheet's data consolidation across formats: the `<dataConsolidate>` element against the records Mac Excel 365 saves
// for it, and an xlsx/xlsb pair of one book saved by Excel.

#include <cstdint>
#include <optional>
#include <string>
#include <utility>
#include <vector>

#include "gtest/gtest.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/data_consolidate_records.h"
#include "io/xlsb/frt_records.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_ids.h"
#include "io/xlsb/record_writer.h"
#include "io/xlsb/writer.h"
#include "sheet.h"
#include "sheet_passthrough.h"
#include "workbook.h"
#include "xlsb_twin_compare.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon::io::xlsb {
namespace {

namespace tc = test;

using HexRecords = std::vector<std::pair<std::uint16_t, std::string>>;

std::string Hex(const std::uint8_t* data, std::size_t size) {
  static constexpr char kDigits[] = "0123456789abcdef";
  std::string out;
  for (std::size_t i = 0; i < size; ++i) {
    out.push_back(kDigits[data[i] >> 4U]);
    out.push_back(kDigits[data[i] & 0x0FU]);
  }
  return out;
}

HexRecords HexOf(const std::vector<std::uint8_t>& stream) {
  HexRecords out;
  for (const FramedRecord& rec : split_records(stream)) {
    out.emplace_back(rec.type, Hex(rec.payload.data, rec.payload.size));
  }
  return out;
}

WorksheetRawExtensions Children(const std::string& xml) {
  WorksheetRawExtensions children;
  replace_raw_child(children, "dataConsolidate", xml);
  return children;
}

/// The records a save writes for `xml`.
std::vector<std::uint8_t> Written(const std::string& xml) {
  std::vector<std::uint8_t> tail;
  splice_data_consolidate(tail, Children(xml));
  return tail;
}

/// The element a load gives for the block `stream`.
std::optional<std::string> Loaded(const std::vector<std::uint8_t>& stream) {
  std::vector<XlsbRecord> records;
  ByteSpan cursor{stream.data(), stream.size()};
  while (cursor.size != 0U) {
    auto rec = read_record(cursor);
    if (!rec) {
      return std::nullopt;
    }
    if (rec.value().type != kBrtEndDCon) {
      records.push_back(rec.value());
    }
  }
  return decode_data_consolidate(records);
}

struct Case {
  const char* element;
  HexRecords records;
  /// The element the records load as; `element` when null.
  const char* loaded = nullptr;
};

const std::vector<Case> kExcelCases = {
    {"<dataConsolidate/>", {{495, "0800"}, {496, ""}}},
    {"<dataConsolidate function=\"average\"/>", {{495, "0000"}, {496, ""}}},
    {"<dataConsolidate function=\"countNums\"/>", {{495, "0100"}, {496, ""}}},
    {"<dataConsolidate function=\"count\"/>", {{495, "0200"}, {496, ""}}},
    {"<dataConsolidate function=\"max\"/>", {{495, "0300"}, {496, ""}}},
    {"<dataConsolidate function=\"min\"/>", {{495, "0400"}, {496, ""}}},
    {"<dataConsolidate function=\"product\"/>", {{495, "0500"}, {496, ""}}},
    {"<dataConsolidate function=\"stdDev\"/>", {{495, "0600"}, {496, ""}}},
    {"<dataConsolidate function=\"stdDevp\"/>", {{495, "0700"}, {496, ""}}},
    {"<dataConsolidate function=\"sum\"/>", {{495, "0800"}, {496, ""}}, "<dataConsolidate/>"},
    {"<dataConsolidate function=\"var\"/>", {{495, "0900"}, {496, ""}}},
    {"<dataConsolidate function=\"varp\"/>", {{495, "0a00"}, {496, ""}}},
    {"<dataConsolidate leftLabels=\"1\"/>", {{495, "0800"}, {496, ""}}, "<dataConsolidate/>"},
    {"<dataConsolidate startLabels=\"1\"/>", {{495, "0801"}, {496, ""}}},
    {"<dataConsolidate topLabels=\"1\"/>", {{495, "0802"}, {496, ""}}},
    {"<dataConsolidate link=\"1\"/>", {{495, "0804"}, {496, ""}}},
    {"<dataConsolidate><dataRefs count=\"0\"/></dataConsolidate>", {{495, "0800"}, {496, ""}}, "<dataConsolidate/>"},
    {"<dataConsolidate function=\"average\" topLabels=\"1\" link=\"1\"><dataRefs count=\"2\">"
     "<dataRef ref=\"A1:B6\" sheet=\"Sheet1\"/><dataRef ref=\"B2\" sheet=\"Sheet1\"/></dataRefs></dataConsolidate>",
     {{495, "0006"},
      {497, "02000000"},
      {499, "000000000000050000000000000001000000000000000600000053006800650065007400310000000000"},
      {499, "000001000000010000000100000001000000000000000600000053006800650065007400310000000000"},
      {498, ""},
      {496, ""}}},
    {"<dataConsolidate><dataRefs count=\"1\"><dataRef name=\"src\"/></dataRefs></dataConsolidate>",
     {{495, "0800"},
      {497, "01000000"},
      {499, "010000001000000010000040000000400000030000007300720063000000000000000000"},
      {498, ""},
      {496, ""}}},
    {"<dataConsolidate><dataRefs count=\"1\"><dataRef name=\"src\" sheet=\"Sheet1\"/></dataRefs></dataConsolidate>",
     {{495, "0800"},
      {497, "01000000"},
      {499, "010000001000000010000040000000400000030000007300720063000600000053006800650065007400310000000000"},
      {498, ""},
      {496, ""}}},
    {"<dataConsolidate><dataRefs count=\"1\"><dataRef ref=\"A1:B6\"/></dataRefs></dataConsolidate>",
     {{495, "0800"},
      {497, "01000000"},
      {499, "000000000000050000000000000001000000000000000000000000000000"},
      {498, ""},
      {496, ""}}},
    {"<dataConsolidate><dataRefs count=\"1\"><dataRef ref=\"A1:B6\" sheet=\"Data\" r:id=\"rId2\"/></dataRefs>"
     "</dataConsolidate>",
     {{495, "0800"},
      {497, "01000000"},
      {499, "00000000000005000000000000000100000000000000040000004400610074006100040000007200490064003200"},
      {498, ""},
      {496, ""}}},
    {"<dataConsolidate><dataRefs count=\"1\"><dataRef ref=\"A1:XFD1048576\" sheet=\"Sheet1\"/></dataRefs>"
     "</dataConsolidate>",
     {{495, "0800"},
      {497, "01000000"},
      {499, "000000000000ffff0f0000000000ff3f0000000000000600000053006800650065007400310000000000"},
      {498, ""},
      {496, ""}}},
};

TEST(XlsbDataConsolidate, ElementWritesExcelsRecordsAndReadsBack) {
  for (const Case& c : kExcelCases) {
    SCOPED_TRACE(c.element);
    const std::vector<std::uint8_t> stream = Written(c.element);
    EXPECT_EQ(HexOf(stream), c.records);
    EXPECT_EQ(unwritten_data_consolidates(Children(c.element)), 0U);
    EXPECT_EQ(Loaded(stream), std::optional<std::string>(c.loaded == nullptr ? c.element : c.loaded));
  }
}

// An element with a part the records have no place for is left out whole and counted.
TEST(XlsbDataConsolidate, ElementOutsideTheRecordsIsCounted) {
  for (const char* xml : {"<dataConsolidate function=\"median\"/>", "<dataConsolidate other=\"1\"/>",
                          "<dataConsolidate><other/>"
                          "</dataConsolidate>",
                          "<dataConsolidate><dataRefs><dataRef/></dataRefs></dataConsolidate>",
                          "<dataConsolidate><dataRefs><dataRef name=\"\"/></dataRefs></dataConsolidate>",
                          "<dataConsolidate><dataRefs><dataRef ref=\"A1\" name=\"n\"/></dataRefs></dataConsolidate>",
                          "<dataConsolidate><dataRefs><dataRef ref=\"A1 B2\"/></dataRefs></dataConsolidate>",
                          "<dataConsolidate><dataRefs><dataRef ref=\"A1:\"/></dataRefs></dataConsolidate>"}) {
    SCOPED_TRACE(xml);
    EXPECT_TRUE(Written(xml).empty());
    EXPECT_EQ(unwritten_data_consolidates(Children(xml)), 1U);
  }
}

// A block with a record outside the layout stays as read, and a save adds none beside it.
TEST(XlsbDataConsolidate, BlockOutsideTheLayoutIsNotDecoded) {
  const auto block = [](const std::vector<std::uint8_t>& head) {
    std::vector<std::uint8_t> out;
    emit_record(out, kBrtBeginDCon, head);
    emit_empty_record(out, kBrtEndDCon);
    return out;
  };
  EXPECT_EQ(Loaded(block({8U, 0U})), std::optional<std::string>("<dataConsolidate/>"));
  EXPECT_EQ(Loaded(block({11U, 0U})), std::nullopt);
  EXPECT_EQ(Loaded(block({8U, 8U})), std::nullopt);
  EXPECT_EQ(Loaded(block({8U})), std::nullopt);

  std::vector<std::uint8_t> kept = block({11U, 0U});
  const std::vector<std::uint8_t> before = kept;
  splice_data_consolidate(kept, Children("<dataConsolidate/>"));
  EXPECT_EQ(kept, before);
}

// The block follows the sheet's own filter and sort state and precedes the custom views, whose filters are theirs.
TEST(XlsbDataConsolidate, BlockStandsBetweenTheFilterAndTheCustomViews) {
  std::vector<std::uint8_t> tail;
  for (const std::uint16_t type : {kBrtBeginScenMan, kBrtEndScenMan, kBrtBeginSortState, kBrtEndSortState,
                                   kBrtBeginUserShViews, kBeginAFilter, kBrtEndAFilter, kBrtEndUserShViews}) {
    emit_empty_record(tail, type);
  }
  splice_data_consolidate(tail, Children("<dataConsolidate/>"));
  std::vector<std::uint16_t> types;
  for (const FramedRecord& rec : split_records(tail)) {
    types.push_back(rec.type);
  }
  EXPECT_EQ(types, (std::vector<std::uint16_t>{kBrtBeginScenMan, kBrtEndScenMan, kBrtBeginSortState, kBrtEndSortState,
                                               kBrtBeginDCon, kBrtEndDCon, kBrtBeginUserShViews, kBeginAFilter,
                                               kBrtEndAFilter, kBrtEndUserShViews}));
}

/// The consolidation block of `package`'s first sheet, after the type of the record before it.
HexRecords BlockOf(const tc::Bytes& package) {
  HexRecords out;
  const std::optional<tc::Bytes> part = tc::ReadPart(package, "xl/worksheets/sheet1.bin");
  if (!part) {
    return out;
  }
  std::uint16_t previous = 0;
  for (const tc::IndexedRecord& rec : tc::SplitPart(*part)) {
    if (rec.type >= kBrtBeginDCon && rec.type <= kBrtDRef) {
      if (out.empty()) {
        out.emplace_back(previous, "");
      }
      out.emplace_back(rec.type, Hex(rec.payload.data(), rec.payload.size()));
    }
    previous = rec.type;
  }
  return out;
}

TEST(XlsbDataConsolidate, ExcelPairConvertsBothWays) {
  const std::string root = FORMULON_FIXTURES_DIR;
  for (const std::string stem :
       {"excel/retained_children_edit/children_0_base", "excel/retained_children_edit/children_8_delete_colsB_D"}) {
    SCOPED_TRACE(stem);
    const tc::Bytes xlsb = tc::ReadBytes(root + "/" + stem + ".xlsb");
    const HexRecords excel = BlockOf(xlsb);
    ASSERT_GT(excel.size(), 2U);
    for (const char* ext : {".xlsx", ".xlsb"}) {
      const tc::Converted converted = tc::ConvertToXlsb(root, stem + ext);
      ASSERT_TRUE(converted.error.empty()) << converted.error;
      EXPECT_EQ(BlockOf(converted.bytes), excel) << ext;
    }
    auto read = read_xlsb(ByteSpan{xlsb.data(), xlsb.size()});
    ASSERT_TRUE(read.has_value()) << read.error().message();
    auto written = write_ooxml(read.value().workbook);
    ASSERT_TRUE(written.has_value()) << written.error().message();
    const auto element = [](const tc::Bytes& package) {
      const std::optional<tc::Bytes> part = tc::ReadPart(package, "xl/worksheets/sheet1.xml");
      const std::string text = part ? std::string(part->begin(), part->end()) : std::string();
      const std::string close = "</dataConsolidate>";
      const std::size_t from = text.find("<dataConsolidate");
      const std::size_t to = text.find(close);
      return from == std::string::npos || to == std::string::npos ? std::string()
                                                                  : text.substr(from, to + close.size() - from);
    };
    const std::string expected = element(tc::ReadBytes(root + "/" + stem + ".xlsx"));
    ASSERT_FALSE(expected.empty());
    EXPECT_EQ(element(written.value()), expected);
  }
}

// A reference into another book keeps its relationship through both formats.
TEST(XlsbDataConsolidate, ReferenceToAnotherBookKeepsItsRelationship) {
  constexpr const char* kElement =
      "<dataConsolidate><dataRefs count=\"1\"><dataRef ref=\"A1:B6\" sheet=\"Data\" r:id=\"rId7\"/></dataRefs>"
      "</dataConsolidate>";
  Workbook wb = Workbook::create();
  replace_raw_child(wb.sheet(0).mutable_raw_extensions(), "dataConsolidate", kElement);
  UnknownRelationship rel;
  rel.id = "rId7";
  rel.type = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath";
  rel.target = "sibling.xlsx";
  rel.target_external = true;
  wb.sheet(0).set_unknown_relationships({rel});
  auto written = write_xlsb_with_result(wb);
  ASSERT_TRUE(written.has_value()) << written.error().message();
  EXPECT_EQ(written.value().diagnostics.deferred_feature_count, 0U);
  auto read = read_xlsb(ByteSpan{written.value().bytes.data(), written.value().bytes.size()});
  ASSERT_TRUE(read.has_value()) << read.error().message();
  const Sheet& back = read.value().workbook.sheet(0);
  ASSERT_EQ(back.raw_extensions().size(), 1U);
  EXPECT_EQ(back.raw_extensions()[0].xml, kElement);
  ASSERT_EQ(back.unknown_relationships().size(), 1U);
  EXPECT_EQ(back.unknown_relationships()[0].id, "rId7");
  EXPECT_EQ(back.unknown_relationships()[0].target, "sibling.xlsx");
  EXPECT_TRUE(back.unknown_relationships()[0].target_external);
}

}  // namespace
}  // namespace formulon::io::xlsb
