// A note's or a thread's anchor cell is part of the used range a save
// declares (`<dimension>`, BrtWsDim), as Excel saves it.

#include <cstddef>
#include <cstdint>
#include <string>
#include <vector>

#include "gtest/gtest.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/record.h"
#include "io/xlsb/writer.h"
#include "io/zip_reader.h"
#include "sheet.h"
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

struct XlsbSheet {
  std::vector<std::uint32_t> dimension;  // rwFirst, rwLast, colFirst, colLast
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

}  // namespace
}  // namespace io
}  // namespace formulon
