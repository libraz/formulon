// Row height provenance: an explicit (custom) height is distinct from an auto
// height that only caches `ht`, in OOXML (`customHeight`) and XLSB
// (`BrtRowHdr` fUnsynced). Also which rows without cells a save writes.

#include <cstdint>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/record.h"
#include "io/xlsb/sheet_record_flags.h"
#include "io/xlsb/writer.h"
#include "sheet.h"
#include "sheet_layout.h"
#include "support/roundtrip_symmetry.h"
#include "workbook.h"

namespace formulon {
namespace {

/// Saves `wb` as `.xlsx` and reads it back.
::testing::AssertionResult ThroughXlsx(const Workbook& wb, Workbook* out) {
  auto saved = io::write_ooxml(wb);
  if (!saved) {
    return ::testing::AssertionFailure() << "write_ooxml failed: " << saved.error().message();
  }
  auto reloaded = io::read_ooxml(test::span_of(saved.value()));
  if (!reloaded) {
    return ::testing::AssertionFailure() << "read_ooxml failed: " << reloaded.error().message();
  }
  *out = std::move(reloaded.value().workbook);
  return ::testing::AssertionSuccess();
}

/// Saves `wb` as `.xlsb` and reads it back.
::testing::AssertionResult ThroughXlsb(const Workbook& wb, Workbook* out) {
  auto saved = io::xlsb::write_xlsb(wb);
  if (!saved) {
    return ::testing::AssertionFailure() << "write_xlsb failed: " << saved.error().message();
  }
  auto reloaded = io::xlsb::read_xlsb(test::span_of(saved.value()));
  if (!reloaded) {
    return ::testing::AssertionFailure() << "read_xlsb failed: " << reloaded.error().message();
  }
  *out = std::move(reloaded.value().workbook);
  return ::testing::AssertionSuccess();
}

constexpr const char* kSheetPart = "xl/worksheets/sheet1.xml";

RowLayout MakeRow(std::uint32_t row, double height, bool custom) {
  RowLayout r;
  r.row = row;
  r.height = height;
  r.has_height = true;
  r.custom_height = custom;
  return r;
}

Workbook MakeWorkbook() {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  auto& rows = wb.sheet(0).mutable_layout().row_overrides;
  rows.push_back(MakeRow(0, 30.0, true));
  rows.push_back(MakeRow(1, 18.0, false));
  return wb;
}

const RowLayout* FindRow(const Workbook& wb, std::uint32_t row) {
  for (const RowLayout& r : wb.sheet(0).layout().row_overrides) {
    if (r.row == row) {
      return &r;
    }
  }
  return nullptr;
}

void ExpectCustomAndAuto(const Workbook& wb) {
  const RowLayout* custom = FindRow(wb, 0);
  const RowLayout* autoh = FindRow(wb, 1);
  ASSERT_NE(custom, nullptr);
  ASSERT_NE(autoh, nullptr);
  EXPECT_TRUE(custom->has_height);
  EXPECT_TRUE(custom->custom_height);
  EXPECT_EQ(custom->height, 30.0);
  EXPECT_TRUE(autoh->has_height);
  EXPECT_FALSE(autoh->custom_height);
  EXPECT_EQ(autoh->height, 18.0);
}

TEST(RowCustomHeight, WriterEmitsCustomHeightOnlyForCustomRows) {
  Workbook wb = MakeWorkbook();
  auto saved = io::write_ooxml(wb);
  ASSERT_TRUE(saved.has_value());
  std::string xml;
  ASSERT_TRUE(test::extract_part(test::span_of(saved.value()), kSheetPart, &xml));
  EXPECT_NE(xml.find("ht=\"30\" customHeight=\"1\""), std::string::npos) << xml;
  EXPECT_NE(xml.find("ht=\"18\""), std::string::npos) << xml;
  EXPECT_EQ(xml.find("ht=\"18\" customHeight"), std::string::npos) << xml;
}

TEST(RowCustomHeight, OoxmlRoundTripKeepsCustomAndAuto) {
  Workbook wb = MakeWorkbook();
  Workbook once = Workbook::create_empty();
  ASSERT_TRUE(ThroughXlsx(wb, &once));
  ExpectCustomAndAuto(once);
  Workbook twice = Workbook::create_empty();
  ASSERT_TRUE(ThroughXlsx(once, &twice));
  ExpectCustomAndAuto(twice);
}

TEST(RowCustomHeight, SaxPathReadsCustomHeight) {
  Workbook wb = MakeWorkbook();
  auto saved = io::write_ooxml(wb);
  ASSERT_TRUE(saved.has_value());
  auto read = io::internal::ReadOoxmlWithSaxThresholdForTesting(test::span_of(saved.value()), 0U);
  ASSERT_TRUE(read.has_value());
  ExpectCustomAndAuto(read.value().workbook);
}

TEST(RowCustomHeight, HtWithoutCustomHeightStaysAuto) {
  Workbook wb = MakeWorkbook();
  Workbook once = Workbook::create_empty();
  ASSERT_TRUE(ThroughXlsx(wb, &once));
  Workbook twice = Workbook::create_empty();
  ASSERT_TRUE(ThroughXlsx(once, &twice));
  const RowLayout* autoh = FindRow(twice, 1);
  ASSERT_NE(autoh, nullptr);
  EXPECT_TRUE(autoh->has_height);
  EXPECT_FALSE(autoh->custom_height);
}

TEST(RowCustomHeight, ExplicitVisibleRowOverridesZeroHeightDefault) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  wb.sheet(0).mutable_format_defaults().zero_height = true;
  RowLayout visible;
  visible.row = 0;
  wb.sheet(0).mutable_layout().row_overrides.push_back(visible);

  auto saved = io::write_ooxml(wb);
  ASSERT_TRUE(saved.has_value());
  std::string xml;
  ASSERT_TRUE(test::extract_part(test::span_of(saved.value()), kSheetPart, &xml));
  EXPECT_NE(xml.find("zeroHeight=\"1\""), std::string::npos) << xml;
  EXPECT_NE(xml.find("<row r=\"1\"/>"), std::string::npos) << xml;
  EXPECT_EQ(xml.find("hidden=\"0\""), std::string::npos) << xml;

  Workbook back = Workbook::create_empty();
  ASSERT_TRUE(ThroughXlsx(wb, &back));
  const RowLayout* row = FindRow(back, 0);
  ASSERT_NE(row, nullptr);
  EXPECT_FALSE(row->hidden);

  Workbook twice = Workbook::create_empty();
  ASSERT_TRUE(ThroughXlsx(back, &twice));
  const RowLayout* second = FindRow(twice, 0);
  ASSERT_NE(second, nullptr);
  EXPECT_FALSE(second->hidden);
}

TEST(RowCustomHeight, XlsbUnsyncedRoundTrips) {
  Workbook wb = MakeWorkbook();
  Workbook back = Workbook::create_empty();
  ASSERT_TRUE(ThroughXlsb(wb, &back));
  const RowLayout* custom = FindRow(back, 0);
  ASSERT_NE(custom, nullptr);
  EXPECT_TRUE(custom->has_height);
  EXPECT_TRUE(custom->custom_height);
  EXPECT_EQ(custom->height, 30.0);
  // fUnsynced clear: the row reads back without a custom override.
  const RowLayout* autoh = FindRow(back, 1);
  EXPECT_TRUE(autoh == nullptr || !autoh->custom_height);
}

TEST(RowCustomHeight, PresentRowsUnderZeroHeightLoadVisible) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  wb.sheet(0).mutable_format_defaults().zero_height = true;
  for (std::uint32_t row = 0; row < 5U; ++row) {
    RowLayout visible;
    visible.row = row;
    wb.sheet(0).mutable_layout().row_overrides.push_back(visible);
    wb.sheet(0).set_cell_value(row, 0, Value::number(1.0));
  }
  // A hidden row with a cell, and a row with a cell but no entry (hidden by the sheet default).
  RowLayout hidden;
  hidden.row = 5;
  hidden.hidden = true;
  wb.sheet(0).mutable_layout().row_overrides.push_back(hidden);
  wb.sheet(0).set_cell_value(5, 0, Value::number(1.0));
  wb.sheet(0).set_cell_value(6, 0, Value::number(1.0));

  auto saved = io::write_ooxml(wb);
  ASSERT_TRUE(saved.has_value());
  std::string xml;
  ASSERT_TRUE(test::extract_part(test::span_of(saved.value()), kSheetPart, &xml));
  EXPECT_EQ(xml.find("hidden=\"0\""), std::string::npos) << xml;
  EXPECT_NE(xml.find("<row r=\"6\" hidden=\"1\">"), std::string::npos) << xml;
  EXPECT_NE(xml.find("<row r=\"7\" hidden=\"1\">"), std::string::npos) << xml;
  EXPECT_NE(xml.find("<row r=\"1\">"), std::string::npos) << xml;

  Workbook back = Workbook::create_empty();
  ASSERT_TRUE(ThroughXlsx(wb, &back));
  for (std::uint32_t row = 0; row < 5U; ++row) {
    const RowLayout* found = FindRow(back, row);
    ASSERT_NE(found, nullptr) << row;
    EXPECT_FALSE(found->hidden) << row;
  }
  for (std::uint32_t row = 5; row < 7U; ++row) {
    const RowLayout* found = FindRow(back, row);
    EXPECT_TRUE(found == nullptr || found->hidden) << row;
  }
}

constexpr std::string_view kNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
// xf k carries built-in number format k (k = 1..4); xf 5 equals xf 0.
constexpr std::string_view kCellXfs =
    "<cellXfs count=\"6\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>"
    "<xf numFmtId=\"1\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/>"
    "<xf numFmtId=\"2\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/>"
    "<xf numFmtId=\"3\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/>"
    "<xf numFmtId=\"4\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/>"
    "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/></cellXfs>";
constexpr std::string_view kDefaultRowHeight20 = "<sheetFormatPr baseColWidth=\"10\" defaultRowHeight=\"20\"/>";
constexpr std::string_view kZeroHeight =
    "<sheetFormatPr baseColWidth=\"10\" defaultRowHeight=\"20\" zeroHeight=\"1\"/>";
constexpr std::string_view kA1B2 =
    "<row r=\"1\"><c r=\"A1\"><v>1</v></c><c r=\"B1\"><v>2</v></c></row>"
    "<row r=\"2\"><c r=\"A2\"><v>3</v></c><c r=\"B2\"><v>4</v></c></row>";

// A one-sheet package whose worksheet holds `format_pr` and `rows` as written, its cell formats `kCellXfs`.
std::vector<std::uint8_t> RowBook(std::string_view format_pr, std::string_view rows) {
  auto saved = Workbook::create().save();
  EXPECT_TRUE(static_cast<bool>(saved));
  if (!saved) {
    return {};
  }
  std::string styles;
  EXPECT_TRUE(test::extract_part(test::span_of(saved.value()), "xl/styles.xml", &styles));
  constexpr std::string_view kEnd = "</cellXfs>";
  const std::size_t first = styles.find("<cellXfs");
  const std::size_t last = styles.find(kEnd);
  if (first == std::string::npos || last == std::string::npos) {
    ADD_FAILURE() << styles;
    return {};
  }
  styles.replace(first, last + kEnd.size() - first, kCellXfs);
  const std::string sheet = std::string("<worksheet xmlns=\"")
                                .append(kNs)
                                .append("\"><dimension ref=\"A1\"/>")
                                .append(format_pr)
                                .append("<sheetData>")
                                .append(rows)
                                .append("</sheetData></worksheet>");
  return test::replace_parts(test::span_of(saved.value()), {{"xl/styles.xml", styles}, {kSheetPart, sheet}});
}

Workbook Load(const std::vector<std::uint8_t>& pkg) {
  auto loaded = io::read_ooxml(test::span_of(pkg));
  EXPECT_TRUE(static_cast<bool>(loaded)) << (loaded ? "" : loaded.error().message());
  return loaded ? std::move(loaded.value().workbook) : Workbook::create_empty();
}

std::string SavedSheetXml(const Workbook& wb) {
  auto saved = io::write_ooxml(wb);
  EXPECT_TRUE(static_cast<bool>(saved));
  std::string xml;
  if (saved) {
    EXPECT_TRUE(test::extract_part(test::span_of(saved.value()), kSheetPart, &xml));
  }
  return xml;
}

struct XlsbRowHeader {
  std::uint32_t row = 0;
  std::uint16_t twips = 0;
  std::uint8_t flags = 0;  // flags2: hidden, collapsed, fUnsynced, fGhostDirty
};

struct XlsbSheetRows {
  std::vector<XlsbRowHeader> headers;
  std::uint32_t dim_first_row = 0;
  std::uint32_t dim_last_row = 0;
};

// The row headers and the `BrtWsDim` rows of `wb` saved as `.xlsb`.
XlsbSheetRows SavedXlsbRows(const Workbook& wb) {
  XlsbSheetRows out;
  auto saved = io::xlsb::write_xlsb(wb);
  EXPECT_TRUE(static_cast<bool>(saved));
  std::string body;
  if (!saved || !test::extract_part(test::span_of(saved.value()), "xl/worksheets/sheet1.bin", &body)) {
    ADD_FAILURE() << "no sheet1.bin";
    return out;
  }
  io::ByteSpan cursor{reinterpret_cast<const std::uint8_t*>(body.data()), body.size()};
  while (cursor.size > 0U) {
    auto rec = io::xlsb::read_record(cursor);
    if (!rec) {
      ADD_FAILURE() << rec.error().message();
      break;
    }
    const io::ByteSpan p = rec.value().payload;
    if (rec.value().type == static_cast<std::uint16_t>(io::xlsb::XlsbRecordType::BrtRowHdr) && p.size >= 12U) {
      out.headers.push_back(XlsbRowHeader{io::xlsb::load_u32(p.data), io::xlsb::load_u16(p.data + 8), p.data[11]});
    } else if (rec.value().type == static_cast<std::uint16_t>(io::xlsb::XlsbRecordType::BrtWsDim) && p.size >= 8U) {
      out.dim_first_row = io::xlsb::load_u32(p.data);
      out.dim_last_row = io::xlsb::load_u32(p.data + 4);
    }
  }
  return out;
}

const XlsbRowHeader* FindHeader(const XlsbSheetRows& rows, std::uint32_t row) {
  for (const XlsbRowHeader& header : rows.headers) {
    if (header.row == row) {
      return &header;
    }
  }
  return nullptr;
}

TEST(RowWrittenWithoutCells, PhoneticFlagAloneDoesNotWriteTheRow) {
  const Workbook wb =
      Load(RowBook(kDefaultRowHeight20, "<row r=\"3\" ph=\"1\"/><row r=\"5\"><c r=\"A5\"><v>1</v></c></row>"));
  const std::string xml = SavedSheetXml(wb);
  EXPECT_EQ(xml.find("<row r=\"3\""), std::string::npos) << xml;
  EXPECT_NE(xml.find("<dimension ref=\"A5\"/>"), std::string::npos) << xml;
  const XlsbSheetRows xlsb = SavedXlsbRows(wb);
  EXPECT_EQ(FindHeader(xlsb, 2U), nullptr);
  EXPECT_EQ(xlsb.dim_first_row, 4U);
  EXPECT_EQ(xlsb.dim_last_row, 4U);
}

TEST(RowWrittenWithoutCells, CustomHeightAloneStatesTheDefaultHeight) {
  const std::vector<std::uint8_t> pkg =
      RowBook(kDefaultRowHeight20, std::string(kA1B2).append("<row r=\"7\" customHeight=\"1\"/>"));
  auto sax = io::internal::ReadOoxmlWithSaxThresholdForTesting(test::span_of(pkg), 0U);
  ASSERT_TRUE(sax.has_value());
  const RowLayout* sax_row = FindRow(sax.value().workbook, 6U);
  ASSERT_NE(sax_row, nullptr);
  EXPECT_TRUE(sax_row->custom_height);
  EXPECT_FALSE(sax_row->has_height);
  const Workbook wb = Load(pkg);
  const RowLayout* row = FindRow(wb, 6U);
  ASSERT_NE(row, nullptr);
  EXPECT_TRUE(row->custom_height);
  EXPECT_FALSE(row->has_height);

  const std::string xml = SavedSheetXml(wb);
  EXPECT_NE(xml.find("<row r=\"7\" ht=\"20\" customHeight=\"1\"/>"), std::string::npos) << xml;
  EXPECT_NE(xml.find("<dimension ref=\"A1:B7\"/>"), std::string::npos) << xml;
  const XlsbSheetRows xlsb = SavedXlsbRows(wb);
  const XlsbRowHeader* header = FindHeader(xlsb, 6U);
  ASSERT_NE(header, nullptr);
  EXPECT_EQ(header->twips, 400U);
  EXPECT_EQ(header->flags, io::xlsb::kRowUnsynced);
  EXPECT_EQ(xlsb.dim_first_row, 0U);
  EXPECT_EQ(xlsb.dim_last_row, 6U);
}

TEST(RowWrittenWithoutCells, RowStyleEqualToDefaultIsWrittenOnZeroHeightSheet) {
  const Workbook wb = Load(RowBook(kZeroHeight, "<row r=\"6\" s=\"5\" customFormat=\"1\"/>"));
  const std::string xml = SavedSheetXml(wb);
  EXPECT_NE(xml.find("<row r=\"6\" customFormat=\"1\"/>"), std::string::npos) << xml;
  EXPECT_NE(xml.find("<dimension ref=\"A6\"/>"), std::string::npos) << xml;
  const XlsbSheetRows xlsb = SavedXlsbRows(wb);
  const XlsbRowHeader* header = FindHeader(xlsb, 5U);
  ASSERT_NE(header, nullptr);
  EXPECT_EQ(header->flags, io::xlsb::kRowGhostDirty);
  EXPECT_EQ(xlsb.dim_first_row, 5U);
  EXPECT_EQ(xlsb.dim_last_row, 5U);
}

// A row or column style index past the cell formats names no style and loads as the default xf, as a cell's does,
// from either format and either worksheet path, so a save does not write the dangling index back.
TEST(RowColumnStyleIndex, AnIndexPastTheCellFormatsLoadsAsTheDefault) {
  const auto expect_default = [](const Workbook& wb, const char* route) {
    const RowLayout* row = FindRow(wb, 2);
    ASSERT_NE(row, nullptr) << route;
    EXPECT_TRUE(row->has_style) << route;
    EXPECT_EQ(row->style_xf, 0U) << route;
    const std::vector<ColumnLayout>& columns = wb.sheet(0).layout().columns;
    ASSERT_EQ(columns.size(), 1U) << route;
    EXPECT_TRUE(columns[0].has_style) << route;
    EXPECT_EQ(columns[0].style_xf, 0U) << route;
    EXPECT_EQ(columns[0].width, 9.0) << route;
  };
  const std::vector<std::uint8_t> xlsx =
      RowBook(std::string(kDefaultRowHeight20) +
                  "<cols><col min=\"2\" max=\"2\" width=\"9\" customWidth=\"1\" style=\"900\"/></cols>",
              "<row r=\"3\" s=\"900\" customFormat=\"1\"/>");
  const Workbook dom = Load(xlsx);
  expect_default(dom, "xlsx");
  auto sax = io::internal::ReadOoxmlWithSaxThresholdForTesting(test::span_of(xlsx), 0U);
  ASSERT_TRUE(sax.has_value());
  expect_default(sax.value().workbook, "xlsx sax");
  EXPECT_EQ(SavedSheetXml(dom).find("900"), std::string::npos);

  // The writers pass an index outside the table through, so a model holding one reaches the .xlsb reader.
  Workbook dangling = Workbook::create();
  RowLayout row;
  row.row = 2;
  row.has_style = true;
  row.style_xf = 900;
  dangling.sheet(0).mutable_layout().row_overrides.push_back(row);
  ColumnLayout column;
  column.first = 1;
  column.last = 1;
  column.width = 9.0;
  column.has_width = true;
  column.custom_width = true;
  column.has_style = true;
  column.style_xf = 900;
  dangling.sheet(0).mutable_layout().columns.push_back(column);
  auto xlsb = io::xlsb::write_xlsb(dangling);
  ASSERT_TRUE(xlsb.has_value());
  auto loaded = io::xlsb::read_xlsb(test::span_of(xlsb.value()));
  ASSERT_TRUE(loaded.has_value());
  expect_default(loaded.value().workbook, "xlsb");
}

TEST(RowColumnLayoutEntries, AnEntryWithoutAPlaceInTheGridIsDroppedAndCounted) {
  const std::vector<std::uint8_t> xlsx =
      RowBook(std::string(kDefaultRowHeight20) +
                  "<cols><col min=\"2\" max=\"2\" width=\"9\" customWidth=\"1\"/>"
                  "<col max=\"3\" width=\"9\"/><col min=\"5\" max=\"4\" hidden=\"1\"/>"
                  "<col min=\"16384\" max=\"16385\" width=\"9\"/><col min=\"7\" max=\"7\" bestFit=\"1\"/></cols>",
              "<row r=\"3\" ht=\"30\" customHeight=\"1\"/><row hidden=\"1\"/><row r=\"x\" hidden=\"1\"/>"
              "<row r=\"0\" hidden=\"1\"/><row r=\"1048576\" hidden=\"1\"/><row r=\"1048577\" hidden=\"1\"/>");
  const auto expect_kept = [](const Workbook& wb, const char* route) {
    const std::vector<ColumnLayout>& columns = wb.sheet(0).layout().columns;
    ASSERT_EQ(columns.size(), 1U) << route;
    EXPECT_EQ(columns[0].first, 1U) << route;
    EXPECT_EQ(columns[0].last, 1U) << route;
    EXPECT_EQ(wb.sheet(0).layout().row_overrides.size(), 2U) << route;
    EXPECT_NE(FindRow(wb, 2U), nullptr) << route;
    EXPECT_NE(FindRow(wb, Sheet::kMaxRows - 1U), nullptr) << route;
  };
  // Three spans and four rows carry state and are dropped; the `bestFit` marker carries none.
  auto dom = io::read_ooxml(test::span_of(xlsx));
  ASSERT_TRUE(dom.has_value());
  expect_kept(dom.value().workbook, "xlsx");
  EXPECT_EQ(dom.value().diagnostics.skipped_feature_count, 7U);
  auto sax = io::internal::ReadOoxmlWithSaxThresholdForTesting(test::span_of(xlsx), 0U);
  ASSERT_TRUE(sax.has_value());
  expect_kept(sax.value().workbook, "xlsx sax");
  EXPECT_EQ(sax.value().diagnostics.skipped_feature_count, 7U);
}

}  // namespace
}  // namespace formulon
