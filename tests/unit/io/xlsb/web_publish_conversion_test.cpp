//
// A sheet's web-publish items across formats: the `<webPublishItems>` element against the records Mac Excel 365 saves
// for it, and an xlsx/xlsb pair of one book saved by Excel.

#include <cstdint>
#include <optional>
#include <string>
#include <utility>
#include <vector>

#include "gtest/gtest.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_ids.h"
#include "io/xlsb/record_writer.h"
#include "io/xlsb/tail_refs.h"
#include "io/xlsb/web_publish_records.h"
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

/// The Excel payload tail of an item with div id `b_7` and destination `file:///tmp/x.htm`.
const std::string kDivAndFile =
    "0300000062005f00370011000000660069006c0065003a002f002f002f0074006d0070002f0078002e00680074006d00";
const std::string kNoRange = "00001000000010000040000000400000";
const std::string kB3C5 = "02000000040000000100000002000000";

WorksheetRawExtensions Children(const std::string& xml) {
  WorksheetRawExtensions children;
  replace_raw_child(children, "webPublishItems", xml);
  return children;
}

/// The records a save writes for `xml`.
std::vector<std::uint8_t> Written(const std::string& xml) {
  std::vector<std::uint8_t> tail;
  splice_web_publish_items(tail, Children(xml));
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
    if (rec.value().type != kBrtEndWebPubItems) {
      records.push_back(rec.value());
    }
  }
  return decode_web_publish_items(records);
}

/// `<webPublishItems>` holding one item with `attrs` around the shared file name.
std::string One(const std::string& source, const std::string& after = "") {
  return "<webPublishItems count=\"1\"><webPublishItem id=\"7\" divId=\"b_7\" " + source +
         " destinationFile=\"file:///tmp/x.htm\"" + after + "/></webPublishItems>";
}

struct Case {
  std::string element;
  std::string item;
  /// The element the records load as; `element` when empty.
  std::string loaded;
};

TEST(XlsbWebPublishItems, ElementWritesExcelsRecordsAndReadsBack) {
  const std::string range = "sourceType=\"range\" sourceRef=\"B3:C5\"";
  const Case cases[] = {
      {One("sourceType=\"sheet\""), "010000000007000000" + kNoRange + "05" + kDivAndFile, ""},
      {One("sourceType=\"printArea\""), "020000000007000000" + kNoRange + "05" + kDivAndFile, ""},
      {One("sourceType=\"autoFilter\""), "030000000007000000" + kNoRange + "05" + kDivAndFile, ""},
      {One(range), "040000000007000000" + kB3C5 + "05" + kDivAndFile, ""},
      {One(range, " title=\"T\""), "040000000007000000" + kB3C5 + "0d" + kDivAndFile + "010000005400", ""},
      {One(range, " autoRepublish=\"1\""), "040200000007000000" + kB3C5 + "05" + kDivAndFile, ""},
      {One(range, " title=\"T\" autoRepublish=\"1\""),
       "040200000007000000" + kB3C5 + "0d" + kDivAndFile + "010000005400", ""},
      {One("sourceType=\"sheet\"", " title=\"\""), "010000000007000000" + kNoRange + "05" + kDivAndFile,
       One("sourceType=\"sheet\"")},
  };
  for (const Case& c : cases) {
    SCOPED_TRACE(c.element);
    const std::vector<std::uint8_t> stream = Written(c.element);
    EXPECT_EQ(HexOf(stream), (HexRecords{{554, "01000000"}, {556, c.item}, {557, ""}, {555, ""}}));
    EXPECT_EQ(unwritten_web_publish_items(Children(c.element)), 0U);
    EXPECT_EQ(Loaded(stream), std::optional<std::string>(c.loaded.empty() ? c.element : c.loaded));
  }
}

// Excel saves chart and PivotTable items in neither format, so they go uncounted; an item the records have no place
// for counts, and the others are still written.
TEST(XlsbWebPublishItems, EveryItemIsWrittenLeftOutLikeExcelOrCounted) {
  const std::string chart = One("sourceType=\"chart\" sourceObject=\"Chart 1\"");
  const std::string pivot = One("sourceType=\"pivotTable\" sourceObject=\"PivotTable1\"");
  for (const std::string& xml : {chart, pivot}) {
    EXPECT_TRUE(Written(xml).empty()) << xml;
    EXPECT_EQ(unwritten_web_publish_items(Children(xml)), 0U) << xml;
  }
  for (const std::string& xml :
       {One("sourceType=\"query\""), One("sourceType=\"range\""), One("sourceType=\"sheet\" sourceRef=\"A1\""),
        One("sourceType=\"range\" sourceRef=\"A1 B2\""), One("sourceType=\"sheet\" other=\"1\""),
        std::string("<webPublishItems><webPublishItem divId=\"a\" sourceType=\"sheet\" destinationFile=\"b\"/>"
                    "</webPublishItems>")}) {
    EXPECT_TRUE(Written(xml).empty()) << xml;
    EXPECT_EQ(unwritten_web_publish_items(Children(xml)), 1U) << xml;
  }
  const std::string mixed =
      "<webPublishItems count=\"2\"><webPublishItem id=\"1\" divId=\"a\" sourceType=\"label\" destinationFile=\"b\"/>"
      "<webPublishItem id=\"2\" divId=\"c\" sourceType=\"sheet\" destinationFile=\"d\"/></webPublishItems>";
  EXPECT_EQ(unwritten_web_publish_items(Children(mixed)), 1U);
  EXPECT_EQ(Loaded(Written(mixed)),
            std::optional<std::string>("<webPublishItems count=\"1\"><webPublishItem id=\"2\" divId=\"c\" "
                                       "sourceType=\"sheet\" destinationFile=\"d\"/></webPublishItems>"));
}

TEST(XlsbWebPublishItems, ItemsAreOrderedByTheirSource) {
  const auto item = [](int id, const std::string& source) {
    return "<webPublishItem id=\"" + std::to_string(id) + "\" divId=\"b\" " + source + " destinationFile=\"f\"/>";
  };
  const std::string sheet = item(9, "sourceType=\"sheet\"");
  const std::string print_area = item(7, "sourceType=\"printArea\"");
  const std::string filter = item(6, "sourceType=\"autoFilter\"");
  const std::string range = item(5, "sourceType=\"range\" sourceRef=\"B3:C5\"");
  const std::string later_range = item(1, "sourceType=\"range\" sourceRef=\"D3:D5\"");
  const auto all = [](const std::string& items) {
    return "<webPublishItems count=\"5\">" + items + "</webPublishItems>";
  };
  EXPECT_EQ(Loaded(Written(all(range + print_area + later_range + sheet + filter))),
            std::optional<std::string>(all(sheet + print_area + filter + range + later_range)));
}

// A block of a source type outside the layout stays as read, and a save adds none beside it.
TEST(XlsbWebPublishItems, BlockOutsideTheLayoutIsNotDecoded) {
  std::vector<std::uint8_t> kept = Written(One("sourceType=\"sheet\""));
  const std::vector<FramedRecord> recs = split_records(kept);
  ASSERT_EQ(recs.size(), 4U);
  kept[static_cast<std::size_t>(recs[1].payload.data - kept.data())] = 5U;
  EXPECT_EQ(Loaded(kept), std::nullopt);
  const std::vector<std::uint8_t> before = kept;
  splice_web_publish_items(kept, Children(One("sourceType=\"printArea\"")));
  EXPECT_EQ(kept, before);
}

// A block kept as records moves its range items with a row insert, an item that republishes on save included.
TEST(XlsbWebPublishItems, KeptRangeItemMovesWithAnInsert) {
  for (const char* after : {"", " autoRepublish=\"1\""}) {
    SCOPED_TRACE(after);
    XlsbSheetTail tail;
    tail.after_hyperlinks = Written(One("sourceType=\"range\" sourceRef=\"B3:C5\"", after));
    StructuralEdit edit;
    edit.row_axis = true;
    edit.is_delete = false;
    edit.index = 3U;
    edit.count = 1U;
    remap_tail_child_refs(tail, edit);
    EXPECT_EQ(Loaded(tail.after_hyperlinks),
              std::optional<std::string>(One("sourceType=\"range\" sourceRef=\"B3:C6\"", after)));
  }
}

TEST(XlsbWebPublishItems, BlockStandsAheadOfTheTableParts) {
  std::vector<std::uint8_t> tail;
  for (const std::uint16_t type : {kBrtMargins, kBrtDrawing, kBrtBeginTableParts, kBrtEndTableParts}) {
    emit_empty_record(tail, type);
  }
  splice_web_publish_items(tail, Children(One("sourceType=\"sheet\"")));
  std::vector<std::uint16_t> types;
  for (const FramedRecord& rec : split_records(tail)) {
    types.push_back(rec.type);
  }
  EXPECT_EQ(types, (std::vector<std::uint16_t>{kBrtMargins, kBrtDrawing, kBrtBeginWebPubItems, kBrtBeginWebPubItem,
                                               kBrtEndWebPubItem, kBrtEndWebPubItems, kBrtBeginTableParts,
                                               kBrtEndTableParts}));
}

/// The web-publish block of `package`'s first sheet, after the type of the record before it.
HexRecords BlockOf(const tc::Bytes& package) {
  HexRecords out;
  const std::optional<tc::Bytes> part = tc::ReadPart(package, "xl/worksheets/sheet1.bin");
  if (!part) {
    return out;
  }
  std::uint16_t previous = 0;
  for (const tc::IndexedRecord& rec : tc::SplitPart(*part)) {
    if (rec.type >= kBrtBeginWebPubItems && rec.type <= kBrtEndWebPubItem) {
      if (out.empty()) {
        out.emplace_back(previous, "");
      }
      out.emplace_back(rec.type, Hex(rec.payload.data(), rec.payload.size()));
    }
    previous = rec.type;
  }
  return out;
}

TEST(XlsbWebPublishItems, ExcelPairConvertsBothWays) {
  const std::string root = FORMULON_FIXTURES_DIR;
  for (const std::string stem :
       {"excel/retained_children_edit/children_0_base", "excel/retained_children_edit/children_1_insert_row4"}) {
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
      const std::string close = "</webPublishItems>";
      const std::size_t from = text.find("<webPublishItems");
      const std::size_t to = text.find(close);
      return from == std::string::npos || to == std::string::npos ? std::string()
                                                                  : text.substr(from, to + close.size() - from);
    };
    const std::string expected = element(tc::ReadBytes(root + "/" + stem + ".xlsx"));
    ASSERT_FALSE(expected.empty());
    EXPECT_EQ(element(written.value()), expected);
  }
}

}  // namespace
}  // namespace formulon::io::xlsb
