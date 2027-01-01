// In-memory XLSB reader tests grouped by cells, formulas, validation, and passthrough.

#include "io/xlsb/reader.h"

#include <array>
#include <cstdint>
#include <cstring>
#include <initializer_list>
#include <optional>
#include <string>
#include <string_view>
#include <vector>

#include "cell.h"
#include "defined_name.h"
#include "external_link.h"
#include "gtest/gtest.h"
#include "io/xlsb/record.h"
#include "io/xlsb/rich_str.h"
#include "io/xlsb/writer.h"
#include "miniz.h"
#include "reader_test_helpers.h"
#include "row_cells.h"
#include "sheet.h"
#include "styles.h"
#include "support/roundtrip_symmetry.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {
using namespace reader_test_support;
TEST(XlsbReader, ReadsTwoSheetsWithRealAndIsstCells) {
  std::vector<PartFile> parts;
  parts.push_back({"[Content_Types].xml", StringToBytes(ContentTypesXml())});
  parts.push_back({"_rels/.rels", StringToBytes(PackageRelsXml())});
  parts.push_back({"xl/_rels/workbook.bin.rels", StringToBytes(WorkbookRelsXml())});
  parts.push_back({"xl/workbook.bin", WorkbookBin()});
  parts.push_back({"xl/worksheets/sheet1.bin", SheetBinReal(123.5)});
  parts.push_back({"xl/worksheets/sheet2.bin", SheetBinIsst(0)});
  parts.push_back({"xl/sharedStrings.bin", SharedStringsBin("hello world")});

  const std::vector<std::uint8_t> archive = BuildZip(parts);
  auto result = read_xlsb(SpanOf(archive));
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message() << " | " << result.error().context();

  const Workbook& wb = result.value().workbook;
  ASSERT_EQ(wb.sheet_count(), 2U);
  EXPECT_EQ(wb.sheet(0).name(), "Alpha");
  EXPECT_EQ(wb.sheet(1).name(), "Beta");

  // Sheet 1: numeric cell.
  const Cell* c0 = wb.sheet(0).cell_at(0, 0);
  ASSERT_NE(c0, nullptr);
  ASSERT_TRUE(c0->cached_value.is_number());
  EXPECT_EQ(c0->cached_value.as_number(), 123.5);

  // Sheet 2: text cell resolved against the SST.
  const Cell* c1 = wb.sheet(1).cell_at(0, 0);
  ASSERT_NE(c1, nullptr);
  ASSERT_TRUE(c1->cached_value.is_text());
  EXPECT_EQ(c1->cached_value.as_text(), "hello world");

  // Audit counter: two literal cells decoded.
  EXPECT_EQ(result.value().cells_read, 2U);
}
// `pkg` with entry `name` left out, every other entry copied in order.
std::vector<std::uint8_t> WithoutEntry(const std::vector<std::uint8_t>& pkg, std::string_view name) {
  mz_zip_archive reader{};
  mz_zip_archive writer{};
  std::vector<std::uint8_t> out;
  if (mz_zip_reader_init_mem(&reader, pkg.data(), pkg.size(), 0) == MZ_FALSE) {
    ADD_FAILURE() << "zip open failed";
    return out;
  }
  bool ok = mz_zip_writer_init_heap(&writer, 0, 4096) != MZ_FALSE;
  for (mz_uint i = 0; ok && i < mz_zip_reader_get_num_files(&reader); ++i) {
    char entry[512];
    mz_zip_reader_get_filename(&reader, i, entry, sizeof(entry));
    if (name == entry) {
      continue;
    }
    std::size_t size = 0;
    void* data = mz_zip_reader_extract_to_heap(&reader, i, &size, 0);
    ok = data != nullptr &&
         mz_zip_writer_add_mem(&writer, entry, data, size, static_cast<mz_uint>(MZ_DEFAULT_COMPRESSION)) != MZ_FALSE;
    mz_free(data);
  }
  mz_zip_reader_end(&reader);
  void* archive = nullptr;
  std::size_t archive_size = 0;
  ok = ok && mz_zip_writer_finalize_heap_archive(&writer, &archive, &archive_size) != MZ_FALSE;
  mz_zip_writer_end(&writer);
  if (ok) {
    out.assign(static_cast<const std::uint8_t*>(archive), static_cast<const std::uint8_t*>(archive) + archive_size);
  } else {
    ADD_FAILURE() << "rezip failed";
  }
  mz_free(archive);
  return out;
}

// A shared-string index past the table reads as a blank coordinate that keeps its style, as a blank record does;
// a package without the sharedStrings part takes the same path. A2 names the saved table's second entry.
TEST(XlsbReader, SharedStringIndexPastTheTableReadsBlank) {
  Workbook wb = Workbook::create();
  CellXf xf;
  xf.num_fmt_id = 10U;
  xf.apply_number_format = true;
  ASSERT_TRUE(wb.set_cell_value(0U, 0U, 0U, Value::text("a")).has_value());
  ASSERT_TRUE(wb.set_cell_value(0U, 1U, 0U, Value::text("b")).has_value());
  ASSERT_TRUE(wb.set_cell_xf_index(0U, 1U, 0U, intern_cell_xf(wb.mutable_styles(), xf)).has_value());
  auto saved = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  const std::vector<std::uint8_t> one_entry = SharedStringsBin("a");
  const std::vector<std::uint8_t> short_table = test::replace_part(SpanOf(saved.value()), "xl/sharedStrings.bin",
                                                                   std::string(one_entry.begin(), one_entry.end()));
  const std::vector<std::uint8_t> no_table = WithoutEntry(saved.value(), "xl/sharedStrings.bin");
  for (const bool has_sst : {true, false}) {
    auto result = read_xlsb(SpanOf(has_sst ? short_table : no_table));
    ASSERT_TRUE(static_cast<bool>(result)) << has_sst << ": " << result.error().message();
    const Workbook& back = result.value().workbook;
    EXPECT_EQ(back.sheet(0).resolve_cell_value(0U, 0U), has_sst ? Value::text("a") : Value::blank()) << has_sst;
    EXPECT_TRUE(back.sheet(0).resolve_cell_value(1U, 0U).is_blank()) << has_sst;
    const std::optional<StyleSlot> a2 = back.sheet(0).cell_style_at(1U, 0U);
    ASSERT_TRUE(a2.has_value()) << has_sst;
    ASSERT_LT(a2->xf, back.styles().cell_xfs.size()) << has_sst;
    EXPECT_EQ(back.styles().cell_xfs[a2->xf].num_fmt_id, 10U) << has_sst;
  }
}

// A rich-string cell reads as its text, the runs dropped as for a rich inline string in .xlsx.
TEST(XlsbReader, RichStringCellReadsAsItsText) {
  std::vector<std::uint8_t> sheet;
  AppendRecord(sheet, 129, {});  // BrtBeginSheet
  AppendRecord(sheet, 145, {});  // BrtBeginSheetData
  std::vector<std::uint8_t> row;
  AppendU32(row, 0U);
  AppendRecord(sheet, 0, row);  // BrtRowHdr
  std::vector<std::uint8_t> cell;
  AppendU32(cell, 1U);  // column B
  for (int i = 0; i < 4; ++i) {
    AppendU8(cell, 0U);  // style and flags
  }
  emit_rich_str(cell, "rich text", {StrRun{0U, 0U}, StrRun{4U, 0U}}, {}, PhoneticProperties{}, false);
  AppendRecord(sheet, static_cast<std::uint16_t>(XlsbRecordType::BrtCellRString), cell);
  AppendRecord(sheet, 146, {});  // BrtEndSheetData
  AppendRecord(sheet, 130, {});  // BrtEndSheet

  std::vector<PartFile> parts;
  parts.push_back({"[Content_Types].xml", StringToBytes(ContentTypesXml())});
  parts.push_back({"_rels/.rels", StringToBytes(PackageRelsXml())});
  parts.push_back({"xl/_rels/workbook.bin.rels", StringToBytes(WorkbookRelsXml())});
  parts.push_back({"xl/workbook.bin", WorkbookBin()});
  parts.push_back({"xl/worksheets/sheet1.bin", sheet});
  parts.push_back({"xl/worksheets/sheet2.bin", SheetBinReal(1.0)});
  auto result = read_xlsb(SpanOf(BuildZip(parts)));
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message() << " | " << result.error().context();
  const Cell* c = result.value().workbook.sheet(0).cell_at(0, 1);
  ASSERT_NE(c, nullptr);
  ASSERT_TRUE(c->cached_value.is_text());
  EXPECT_EQ(c->cached_value.as_text(), "rich text");
}

std::vector<std::uint8_t> U32Payload(std::initializer_list<std::uint32_t> values) {
  std::vector<std::uint8_t> p;
  for (const std::uint32_t v : values) {
    AppendU32(p, v);
  }
  return p;
}

// BrtColInfo: colFirst, colLast, coldx, ixfe, flags (fUserSet).
std::vector<std::uint8_t> ColInfoPayload(std::uint32_t first, std::uint32_t last) {
  std::vector<std::uint8_t> p = U32Payload({first, last, 20U * 256U, 0U});
  AppendU8(p, 0x02);
  AppendU8(p, 0);
  return p;
}

// BrtHLink with an internal location; `null_rid` writes the null relationship id.
std::vector<std::uint8_t> HyperlinkPayload(std::uint32_t rw_first, std::uint32_t rw_last, std::uint32_t col_first,
                                           std::uint32_t col_last, bool null_rid = false) {
  std::vector<std::uint8_t> p = U32Payload({rw_first, rw_last, col_first, col_last});
  if (null_rid) {
    AppendU32(p, 0xFFFFFFFFU);
  } else {
    AppendXLWideString(p, "");
  }
  AppendXLWideString(p, "Beta!A1");
  AppendXLWideString(p, "");
  AppendXLWideString(p, "");
  return p;
}

// Reads a two-sheet workbook whose first sheet part is `sheet1`.
Expected<XlsbReadResult, Error> ReadWithSheet1(const std::vector<std::uint8_t>& sheet1) {
  std::vector<PartFile> parts;
  parts.push_back({"[Content_Types].xml", StringToBytes(ContentTypesXml())});
  parts.push_back({"_rels/.rels", StringToBytes(PackageRelsXml())});
  parts.push_back({"xl/_rels/workbook.bin.rels", StringToBytes(WorkbookRelsXml())});
  parts.push_back({"xl/workbook.bin", WorkbookBin()});
  parts.push_back({"xl/worksheets/sheet1.bin", sheet1});
  parts.push_back({"xl/worksheets/sheet2.bin", SheetBinReal(1.0)});
  const std::vector<std::uint8_t> archive = BuildZip(parts);
  return read_xlsb(SpanOf(archive));
}

TEST(XlsbReader, ReversedMergeCornersLoadNormalised) {
  std::vector<std::uint8_t> sheet;
  AppendRecord(sheet, 129, {});                            // BrtBeginSheet
  AppendRecord(sheet, 145, {});                            // BrtBeginSheetData
  AppendRecord(sheet, 146, {});                            // BrtEndSheetData
  AppendRecord(sheet, 176, U32Payload({3U, 1U, 2U, 0U}));  // BrtMergeCell
  AppendRecord(sheet, 130, {});                            // BrtEndSheet

  auto result = ReadWithSheet1(sheet);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message() << " | " << result.error().context();
  const auto& merges = result.value().workbook.sheet(0).merges();
  ASSERT_EQ(merges.size(), 1U);
  EXPECT_EQ(merges[0].first_row, 1U);
  EXPECT_EQ(merges[0].last_row, 3U);
  EXPECT_EQ(merges[0].first_col, 0U);
  EXPECT_EQ(merges[0].last_col, 2U);
}

TEST(XlsbReader, ReversedHyperlinkCornersLoadNormalised) {
  std::vector<std::uint8_t> sheet;
  AppendRecord(sheet, 129, {});
  AppendRecord(sheet, 145, {});
  AppendRecord(sheet, 146, {});
  AppendRecord(sheet, 494, HyperlinkPayload(3U, 1U, 2U, 0U));  // BrtHLink
  AppendRecord(sheet, 130, {});

  auto result = ReadWithSheet1(sheet);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message() << " | " << result.error().context();
  const auto& links = result.value().workbook.sheet(0).hyperlinks();
  ASSERT_EQ(links.size(), 1U);
  EXPECT_EQ(links[0].row, 1U);
  EXPECT_EQ(links[0].last_row, 3U);
  EXPECT_EQ(links[0].col, 0U);
  EXPECT_EQ(links[0].last_col, 2U);
}

TEST(XlsbReader, NullRelationshipIdHyperlinkLoadsWithoutARelationship) {
  std::vector<std::uint8_t> sheet;
  AppendRecord(sheet, 129, {});
  AppendRecord(sheet, 145, {});
  AppendRecord(sheet, 146, {});
  AppendRecord(sheet, 494, HyperlinkPayload(0U, 0U, 0U, 0U, /*null_rid=*/true));
  AppendRecord(sheet, 494, HyperlinkPayload(1U, 1U, 0U, 0U));
  AppendRecord(sheet, 130, {});

  auto result = ReadWithSheet1(sheet);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message() << " | " << result.error().context();
  const auto& links = result.value().workbook.sheet(0).hyperlinks();
  ASSERT_EQ(links.size(), 2U);
  EXPECT_TRUE(links[0].rid.empty());
  EXPECT_EQ(links[0].location, "Beta!A1");
  EXPECT_EQ(links[1].row, 1U);
  EXPECT_EQ(result.value().skipped_feature_count, 0U);
}

TEST(XlsbReader, OffGridColumnMergeAndHyperlinkRangesAreDroppedAndCounted) {
  std::vector<std::uint8_t> sheet;
  AppendRecord(sheet, 129, {});
  AppendRecord(sheet, 390, {});
  AppendRecord(sheet, 60, ColInfoPayload(2, Sheet::kMaxCols));
  AppendRecord(sheet, 60, ColInfoPayload(7, 8));
  AppendRecord(sheet, 391, {});
  AppendRecord(sheet, 145, {});
  AppendRecord(sheet, 146, {});
  AppendRecord(sheet, 176, U32Payload({0U, Sheet::kMaxRows, 0U, 1U}));
  AppendRecord(sheet, 176, U32Payload({0U, 1U, 0U, 1U}));
  AppendRecord(sheet, 494, HyperlinkPayload(0U, 0U, 0U, Sheet::kMaxCols));
  AppendRecord(sheet, 494, HyperlinkPayload(4U, 4U, 0U, 0U));
  AppendRecord(sheet, 130, {});

  auto result = ReadWithSheet1(sheet);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message() << " | " << result.error().context();
  const Sheet& loaded = result.value().workbook.sheet(0);
  ASSERT_EQ(loaded.layout().columns.size(), 1U);
  EXPECT_EQ(loaded.layout().columns[0].first, 7U);
  ASSERT_EQ(loaded.merges().size(), 1U);
  EXPECT_EQ(loaded.merges()[0].last_row, 1U);
  ASSERT_EQ(loaded.hyperlinks().size(), 1U);
  EXPECT_EQ(loaded.hyperlinks()[0].row, 4U);
  EXPECT_EQ(result.value().skipped_feature_count, 3U);
}

TEST(XlsbReader, HyperlinkWithTrailingBytesIsSkippedAndCounted) {
  std::vector<std::uint8_t> link = HyperlinkPayload(0U, 0U, 0U, 0U);
  AppendU8(link, 0);
  std::vector<std::uint8_t> sheet;
  AppendRecord(sheet, 129, {});
  AppendRecord(sheet, 145, {});
  AppendRecord(sheet, 146, {});
  AppendRecord(sheet, 494, link);
  AppendRecord(sheet, 130, {});

  auto result = ReadWithSheet1(sheet);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message() << " | " << result.error().context();
  EXPECT_TRUE(result.value().workbook.sheet(0).hyperlinks().empty());
  EXPECT_EQ(result.value().skipped_feature_count, 1U);
}

TEST(XlsbReader, ReversedColumnSpanIsDroppedAndCounted) {
  std::vector<std::uint8_t> sheet;
  AppendRecord(sheet, 129, {});
  AppendRecord(sheet, 390, {});                   // BrtBeginColInfos
  AppendRecord(sheet, 60, ColInfoPayload(5, 2));  // BrtColInfo
  AppendRecord(sheet, 60, ColInfoPayload(7, 8));
  AppendRecord(sheet, 391, {});  // BrtEndColInfos
  AppendRecord(sheet, 145, {});
  AppendRecord(sheet, 146, {});
  AppendRecord(sheet, 130, {});

  auto result = ReadWithSheet1(sheet);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message() << " | " << result.error().context();
  const auto& columns = result.value().workbook.sheet(0).layout().columns;
  ASSERT_EQ(columns.size(), 1U);
  EXPECT_EQ(columns[0].first, 7U);
  EXPECT_EQ(columns[0].last, 8U);
  EXPECT_EQ(result.value().skipped_feature_count, 1U);
}

TEST(XlsbReader, OffGridEmptyRowHeaderIsSkippedAndCounted) {
  std::vector<std::uint8_t> sheet;
  AppendRecord(sheet, 129, {});
  AppendRecord(sheet, 145, {});
  AppendRecord(sheet, 0, U32Payload({Sheet::kMaxRows}));  // BrtRowHdr past the grid
  AppendRecord(sheet, 0, U32Payload({2U}));
  std::vector<std::uint8_t> cell = U32Payload({0U, 0U});  // column, style + fPhShow
  AppendDouble(cell, 4.0);
  AppendRecord(sheet, 5, cell);  // BrtCellReal
  AppendRecord(sheet, 146, {});
  AppendRecord(sheet, 130, {});

  auto result = ReadWithSheet1(sheet);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message() << " | " << result.error().context();
  const Cell* c = result.value().workbook.sheet(0).cell_at(2, 0);
  ASSERT_NE(c, nullptr);
  EXPECT_EQ(c->cached_value.as_number(), 4.0);
  EXPECT_EQ(result.value().skipped_feature_count, 1U);
}

TEST(XlsbReader, DecodesWorksheetFormatDefaults) {
  std::vector<PartFile> parts;
  parts.push_back({"[Content_Types].xml", StringToBytes(ContentTypesXml())});
  parts.push_back({"_rels/.rels", StringToBytes(PackageRelsXml())});
  parts.push_back({"xl/_rels/workbook.bin.rels", StringToBytes(WorkbookRelsXml())});
  parts.push_back({"xl/workbook.bin", WorkbookBin()});
  parts.push_back({"xl/worksheets/sheet1.bin", SheetBinWorksheetFormat(WorksheetFormatPayload(3200U, 10U, 375U, 1U))});
  parts.push_back({"xl/worksheets/sheet2.bin", SheetBinReal(1.0)});

  auto result = read_xlsb(SpanOf(BuildZip(parts)));
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message() << " | " << result.error().context();
  const SheetFormatDefaults& defaults = result.value().workbook.sheet(0).format_defaults();
  EXPECT_EQ(defaults.base_col_width, 10.0);
  EXPECT_TRUE(defaults.has_default_col_width);
  EXPECT_EQ(defaults.default_col_width, 12.5);
  EXPECT_TRUE(defaults.has_default_row_height);
  EXPECT_EQ(defaults.default_row_height, 18.75);
}
TEST(XlsbReader, KeepsVisibleRowsWhenWorksheetFormatFollowsRows) {
  std::vector<PartFile> parts;
  parts.push_back({"[Content_Types].xml", StringToBytes(ContentTypesXml())});
  parts.push_back({"_rels/.rels", StringToBytes(PackageRelsXml())});
  parts.push_back({"xl/_rels/workbook.bin.rels", StringToBytes(WorkbookRelsXml())});
  parts.push_back({"xl/workbook.bin", WorkbookBin()});
  parts.push_back({"xl/worksheets/sheet1.bin", SheetBinVisibleRowBeforeWorksheetFormat()});
  parts.push_back({"xl/worksheets/sheet2.bin", SheetBinReal(1.0)});

  auto result = read_xlsb(SpanOf(BuildZip(parts)));
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message() << " | " << result.error().context();
  const Sheet& sheet = result.value().workbook.sheet(0);
  ASSERT_TRUE(sheet.format_defaults().zero_height);
  ASSERT_EQ(sheet.layout().row_overrides.size(), 1U);
  EXPECT_EQ(sheet.layout().row_overrides[0].row, 4U);
  EXPECT_FALSE(sheet.layout().row_overrides[0].hidden);
}
TEST(XlsbReader, DecodesAbsentAndExcelCompatibleWorksheetFormatDefaults) {
  const auto read_defaults = [](const std::vector<std::uint8_t>& payload) {
    std::vector<PartFile> parts;
    parts.push_back({"[Content_Types].xml", StringToBytes(ContentTypesXml())});
    parts.push_back({"_rels/.rels", StringToBytes(PackageRelsXml())});
    parts.push_back({"xl/_rels/workbook.bin.rels", StringToBytes(WorkbookRelsXml())});
    parts.push_back({"xl/workbook.bin", WorkbookBin()});
    parts.push_back({"xl/worksheets/sheet1.bin", SheetBinWorksheetFormat(payload)});
    parts.push_back({"xl/worksheets/sheet2.bin", SheetBinReal(1.0)});
    return read_xlsb(SpanOf(BuildZip(parts)));
  };

  auto absent = read_defaults(WorksheetFormatPayload(0xFFFFFFFFU, 8U, 300U, 0U));
  ASSERT_TRUE(static_cast<bool>(absent)) << absent.error().message() << " | " << absent.error().context();
  const SheetFormatDefaults& absent_defaults = absent.value().workbook.sheet(0).format_defaults();
  EXPECT_EQ(absent_defaults.base_col_width, 8.0);
  EXPECT_FALSE(absent_defaults.has_default_col_width);
  EXPECT_EQ(absent_defaults.default_col_width, 0.0);
  // The record always carries the default row height; fUnsynced alone marks it custom.
  EXPECT_TRUE(absent_defaults.has_default_row_height);
  EXPECT_EQ(absent_defaults.default_row_height, 15.0);
  EXPECT_FALSE(absent_defaults.custom_height);

  auto excel = read_defaults(WorksheetFormatPayload(0xFFFFFFFFU, 10U, 400U, 0U));
  ASSERT_TRUE(static_cast<bool>(excel)) << excel.error().message() << " | " << excel.error().context();
  const SheetFormatDefaults& excel_defaults = excel.value().workbook.sheet(0).format_defaults();
  EXPECT_EQ(excel_defaults.base_col_width, 10.0);
  EXPECT_FALSE(excel_defaults.has_default_col_width);
  EXPECT_TRUE(excel_defaults.has_default_row_height);
  EXPECT_EQ(excel_defaults.default_row_height, 20.0);

  auto zero = read_defaults(WorksheetFormatPayload(0U, 8U, 0U, 2U));
  ASSERT_TRUE(static_cast<bool>(zero)) << zero.error().message() << " | " << zero.error().context();
  const SheetFormatDefaults& zero_defaults = zero.value().workbook.sheet(0).format_defaults();
  EXPECT_TRUE(zero_defaults.has_default_col_width);
  EXPECT_EQ(zero_defaults.default_col_width, 0.0);
  EXPECT_TRUE(zero_defaults.has_default_row_height);
  EXPECT_EQ(zero_defaults.default_row_height, 0.0);
}
TEST(XlsbReader, RowStylePresenceUsesFGhostDirtyFlag) {
  std::vector<PartFile> parts;
  parts.push_back({"[Content_Types].xml", StringToBytes(ContentTypesXml())});
  parts.push_back({"_rels/.rels", StringToBytes(PackageRelsXml())});
  parts.push_back({"xl/_rels/workbook.bin.rels", StringToBytes(WorkbookRelsXml())});
  parts.push_back({"xl/workbook.bin", WorkbookBin()});
  parts.push_back({"xl/worksheets/sheet1.bin", SheetBinRowStyles()});
  parts.push_back({"xl/worksheets/sheet2.bin", SheetBinReal(1.0)});

  const std::vector<std::uint8_t> archive = BuildZip(parts);
  auto result = read_xlsb(SpanOf(archive));
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message() << " | " << result.error().context();
  const auto& rows = result.value().workbook.sheet(0).layout().row_overrides;
  ASSERT_EQ(rows.size(), 2U);
  const auto find_row = [&rows](std::uint32_t row) -> const RowLayout* {
    for (const RowLayout& candidate : rows) {
      if (candidate.row == row) {
        return &candidate;
      }
    }
    return nullptr;
  };
  const RowLayout* style_zero = find_row(0U);
  const RowLayout* style_one = find_row(1U);
  ASSERT_NE(style_zero, nullptr);
  ASSERT_NE(style_one, nullptr);
  EXPECT_TRUE(style_zero->has_style);
  EXPECT_EQ(style_zero->style_xf, 0U);
  EXPECT_TRUE(style_one->has_style);
  EXPECT_EQ(style_one->style_xf, 1U);
  EXPECT_EQ(find_row(2U), nullptr);
}

/// `BrtBeginExternalBook` payload: `sbt`, then a rel id (a DDE or OLE link's
/// body is not one, so its bytes are arbitrary).
std::vector<std::uint8_t> LinkPart(std::uint16_t sbt, std::string_view body) {
  std::vector<std::uint8_t> p;
  p.push_back(static_cast<std::uint8_t>(sbt & 0xFFU));
  p.push_back(static_cast<std::uint8_t>(sbt >> 8U));
  p.insert(p.end(), body.begin(), body.end());
  std::vector<std::uint8_t> part;
  AppendRecord(part, 360, p);
  return part;
}

std::vector<std::uint8_t> WorkbookCarryingBooks(const std::vector<std::vector<std::uint8_t>>& books) {
  std::vector<std::uint8_t> bin = WorkbookBin();
  bin.resize(bin.size() - 3U);  // BrtEndBook: 2-byte type, 1-byte size.
  AppendRecord(bin, 353, {});
  for (const std::vector<std::uint8_t>& book : books) {
    bin.insert(bin.end(), book.begin(), book.end());
  }
  AppendRecord(bin, 354, {});
  AppendRecord(bin, 132, {});
  return bin;
}

std::vector<std::uint8_t> SupBookSrc(std::string_view rel_id) {
  std::vector<std::uint8_t> p;
  AppendXLWideString(p, rel_id);
  std::vector<std::uint8_t> rec;
  AppendRecord(rec, 355, p);
  return rec;
}

std::string WorkbookRelsWithLinks(std::size_t count) {
  std::string rels = WorkbookRelsXml();
  std::string links;
  for (std::size_t i = 1; i <= count; ++i) {
    links += "<Relationship Id=\"rIdL" + std::to_string(i) +
             "\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink\" "
             "Target=\"externalLinks/externalLink" +
             std::to_string(i) + ".bin\"/>";
  }
  rels.insert(rels.rfind("</Relationships>"), links);
  return rels;
}

Workbook ReadWithLinks(const std::vector<std::vector<std::uint8_t>>& books,
                       const std::vector<std::vector<std::uint8_t>>& link_parts) {
  std::vector<PartFile> parts;
  parts.push_back({"[Content_Types].xml", StringToBytes(ContentTypesXml())});
  parts.push_back({"_rels/.rels", StringToBytes(PackageRelsXml())});
  parts.push_back({"xl/_rels/workbook.bin.rels", StringToBytes(WorkbookRelsWithLinks(link_parts.size()))});
  parts.push_back({"xl/workbook.bin", WorkbookCarryingBooks(books)});
  parts.push_back({"xl/worksheets/sheet1.bin", SheetBinReal(1.0)});
  parts.push_back({"xl/worksheets/sheet2.bin", SheetBinIsst(0)});
  parts.push_back({"xl/sharedStrings.bin", SharedStringsBin("x")});
  for (std::size_t i = 0; i < link_parts.size(); ++i) {
    parts.push_back({"xl/externalLinks/externalLink" + std::to_string(i + 1U) + ".bin", link_parts[i]});
  }
  const std::vector<std::uint8_t> archive = BuildZip(parts);
  auto result = read_xlsb(SpanOf(archive));
  EXPECT_TRUE(static_cast<bool>(result)) << (result ? "" : result.error().message());
  return result ? std::move(result.value().workbook) : Workbook::create_empty();
}

/// An external-book link part: `sbt` 0, a rel id, one sheet named `Data`.
std::vector<std::uint8_t> BookLinkPart() {
  std::vector<std::uint8_t> p;
  p.push_back(0);
  p.push_back(0);
  AppendXLWideString(p, "rId1");
  std::vector<std::uint8_t> part;
  AppendRecord(part, 360, p);
  std::vector<std::uint8_t> tabs;
  AppendU32(tabs, 1);
  AppendXLWideString(tabs, "Data");
  AppendRecord(part, 359, tabs);
  return part;
}

TEST(XlsbReader, SupBookKindOneIsDdeAndTwoIsOle) {
  const Workbook wb = ReadWithLinks({SupBookSrc("rIdL1"), SupBookSrc("rIdL2"), SupBookSrc("rIdL3")},
                                    {LinkPart(1, "dde-topic"), LinkPart(2, "ole-progid"), BookLinkPart()});
  ASSERT_EQ(wb.external_links().size(), 3U);
  EXPECT_EQ(wb.external_links()[0].kind, ExternalLinkRecord::Kind::kDdeLink);
  EXPECT_EQ(wb.external_links()[1].kind, ExternalLinkRecord::Kind::kOleLink);
  EXPECT_EQ(wb.external_links()[2].kind, ExternalLinkRecord::Kind::kExternalBook);
  EXPECT_EQ(wb.external_links()[2].book.sheet_names, (std::vector<std::string>{"Data"}));
  EXPECT_TRUE(wb.external_links()[0].book.sheet_names.empty());
  EXPECT_TRUE(wb.external_links()[0].body_rel_id.empty());
}

TEST(XlsbReader, SupBookKindAddinEntryKeepsLaterLinkNumbers) {
  std::vector<std::uint8_t> addin;
  AppendRecord(addin, 667, {});
  const Workbook wb = ReadWithLinks({addin, SupBookSrc("rIdL1")}, {BookLinkPart()});
  ASSERT_EQ(wb.external_links().size(), 2U);
  EXPECT_EQ(wb.external_links()[0].index, 1U);
  EXPECT_EQ(wb.external_links()[1].index, 2U);
  EXPECT_EQ(wb.external_links()[1].book.sheet_names, (std::vector<std::string>{"Data"}));
}

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
