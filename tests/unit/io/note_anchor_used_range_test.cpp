// A note's or a thread's anchor cell is part of the used range a save
// declares (`<dimension>`, BrtWsDim), and a BrtRowHdr's column spans cover
// its whole 16-row block, note anchors included, as Excel saves them.

#include <cstddef>
#include <cstdint>
#include <string>
#include <utility>
#include <vector>

#include "gtest/gtest.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/record.h"
#include "io/xlsb/writer.h"
#include "io/zip_reader.h"
#include "sheet.h"
#include "sheet_layout.h"
#include "sheet_metadata.h"
#include "threaded_comment.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace {

ByteSpan Span(const std::vector<std::uint8_t>& v) {
  return ByteSpan{v.data(), v.size()};
}

std::uint32_t U32(const ByteSpan& p, std::size_t at) {
  return static_cast<std::uint32_t>(p.data[at]) | (static_cast<std::uint32_t>(p.data[at + 1U]) << 8) |
         (static_cast<std::uint32_t>(p.data[at + 2U]) << 16) | (static_cast<std::uint32_t>(p.data[at + 3U]) << 24);
}

std::string EntryText(const std::vector<std::uint8_t>& package, const char* name) {
  ZipReader zip;
  EXPECT_TRUE(static_cast<bool>(zip.open(Span(package))));
  auto entry = zip.read_entry(name);
  if (!entry) {
    ADD_FAILURE() << name << " missing";
    return {};
  }
  return std::string(entry.value().begin(), entry.value().end());
}

std::string XlsxDimension(const Workbook& wb) {
  auto saved = write_ooxml(wb);
  EXPECT_TRUE(static_cast<bool>(saved));
  if (!saved) {
    return {};
  }
  const std::string xml = EntryText(saved.value(), "xl/worksheets/sheet1.xml");
  const std::string open = "<dimension ref=\"";
  const std::size_t start = xml.find(open);
  if (start == std::string::npos) {
    return "(none)";
  }
  const std::size_t from = start + open.size();
  return xml.substr(from, xml.find('"', from) - from);
}

struct RowHeader {
  std::uint32_t row;
  std::vector<std::pair<std::uint32_t, std::uint32_t>> spans;
};

struct XlsbSheet {
  std::vector<std::uint32_t> dimension;  // rwFirst, rwLast, colFirst, colLast
  std::vector<RowHeader> rows;
};

XlsbSheet SavedXlsbSheet(const Workbook& wb) {
  XlsbSheet out;
  auto saved = xlsb::write_xlsb(wb);
  EXPECT_TRUE(static_cast<bool>(saved));
  if (!saved) {
    return out;
  }
  const std::string bytes = EntryText(saved.value(), "xl/worksheets/sheet1.bin");
  ByteSpan cursor{reinterpret_cast<const std::uint8_t*>(bytes.data()), bytes.size()};
  while (cursor.size > 0U) {
    auto record = xlsb::read_record(cursor);
    if (!record) {
      ADD_FAILURE() << "unreadable record";
      break;
    }
    const ByteSpan p = record.value().payload;
    if (record.value().type == static_cast<std::uint16_t>(xlsb::XlsbRecordType::BrtWsDim) && p.size >= 16U) {
      out.dimension = {U32(p, 0U), U32(p, 4U), U32(p, 8U), U32(p, 12U)};
    }
    if (record.value().type == static_cast<std::uint16_t>(xlsb::XlsbRecordType::BrtRowHdr) && p.size >= 17U) {
      RowHeader header{U32(p, 0U), {}};
      const std::uint32_t count = U32(p, 13U);
      for (std::uint32_t i = 0; i < count && 17U + 8U * (i + 1U) <= p.size; ++i) {
        header.spans.emplace_back(U32(p, 17U + 8U * i), U32(p, 21U + 8U * i));
      }
      out.rows.push_back(header);
    }
  }
  return out;
}

Workbook OneSheet() {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  return wb;
}

TEST(NoteAnchorUsedRange, XlsxDimensionReachesANoteOutsideTheCells) {
  Workbook wb = OneSheet();
  wb.sheet(0).set_cell_value(0U, 0U, Value::number(1.0));
  wb.sheet(0).mutable_comments().emplace_back(4U, 3U, "A", "note");
  EXPECT_EQ(XlsxDimension(wb), "A1:D5");
}

TEST(NoteAnchorUsedRange, XlsxDimensionOfANoteAloneIsItsCell) {
  Workbook wb = OneSheet();
  wb.sheet(0).mutable_comments().emplace_back(2U, 1U, "A", "note");
  EXPECT_EQ(XlsxDimension(wb), "B3");
}

TEST(NoteAnchorUsedRange, XlsxDimensionReachesAThread) {
  Workbook wb = OneSheet();
  wb.sheet(0).set_cell_value(1U, 1U, Value::number(1.0));
  ThreadedComment thread;
  thread.id = "{22222222-AAAA-4BBB-8CCC-DDDDDDDDDDDD}";
  thread.row = 6U;
  thread.col = 5U;
  thread.text = "thread";
  thread.person_id = "{11111111-AAAA-4BBB-8CCC-DDDDDDDDDDDD}";
  thread.created = "2026-01-01T00:00:00.00";
  ASSERT_TRUE(static_cast<bool>(wb.add_person(Person{thread.person_id, "Alice", "alice", "None"})));
  ASSERT_TRUE(static_cast<bool>(wb.add_threaded_comment(0U, thread)));
  EXPECT_EQ(XlsxDimension(wb), "B2:F7");
}

TEST(NoteAnchorUsedRange, XlsbDimensionReachesANote) {
  Workbook wb = OneSheet();
  wb.sheet(0).set_cell_value(1U, 1U, Value::number(1.0));
  wb.sheet(0).mutable_comments().emplace_back(0U, 4U, "A", "note");
  const XlsbSheet sheet = SavedXlsbSheet(wb);
  EXPECT_EQ(sheet.dimension, (std::vector<std::uint32_t>{0U, 1U, 1U, 4U}));
}

// A row written only for its height takes its block's spans too.
TEST(NoteAnchorUsedRange, XlsbRowSpansCoverTheirSixteenRowBlock) {
  Workbook wb = OneSheet();
  Sheet& s = wb.sheet(0);
  s.set_cell_value(0U, 0U, Value::number(1.0));
  s.set_cell_value(1U, 2U, Value::number(2.0));
  s.set_cell_value(15U, 1U, Value::number(3.0));
  s.set_cell_value(16U, 4U, Value::number(4.0));
  RowLayout tall;
  tall.row = 2U;
  tall.height = 30.0;
  tall.has_height = true;
  tall.custom_height = true;
  s.mutable_layout().row_overrides.push_back(tall);
  const XlsbSheet sheet = SavedXlsbSheet(wb);
  ASSERT_EQ(sheet.rows.size(), 5U);
  using Spans = std::vector<std::pair<std::uint32_t, std::uint32_t>>;
  const std::uint32_t block_rows[] = {0U, 1U, 2U, 15U};
  for (std::size_t i = 0; i < 4U; ++i) {
    EXPECT_EQ(sheet.rows[i].row, block_rows[i]);
    EXPECT_EQ(sheet.rows[i].spans, (Spans{{0U, 2U}})) << sheet.rows[i].row;
  }
  EXPECT_EQ(sheet.rows[4].row, 16U);
  EXPECT_EQ(sheet.rows[4].spans, (Spans{{4U, 4U}}));
}

TEST(NoteAnchorUsedRange, XlsbRowSpansTakeTheBlocksNoteAnchors) {
  Workbook wb = OneSheet();
  Sheet& s = wb.sheet(0);
  s.set_cell_value(0U, 1U, Value::number(1.0));
  s.mutable_comments().emplace_back(3U, 6U, "A", "in the block");
  s.mutable_comments().emplace_back(40U, 9U, "A", "an empty block");
  s.mutable_comments().emplace_back(5U, 2000U, "A", "another segment");
  const XlsbSheet sheet = SavedXlsbSheet(wb);
  ASSERT_EQ(sheet.rows.size(), 1U);
  using Spans = std::vector<std::pair<std::uint32_t, std::uint32_t>>;
  EXPECT_EQ(sheet.rows[0].spans, (Spans{{1U, 6U}, {2000U, 2000U}}));
}

}  // namespace
}  // namespace io
}  // namespace formulon
