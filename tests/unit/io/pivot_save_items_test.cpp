//
// What an .xlsx save writes for a pivot's `<rowItems>` / `<colItems>` and its
// cache's `refreshOnLoad`: lines generated from the projected report for an
// edited table, the bytes read for an untouched one, and a rebuild on open
// whenever an edited table gets no lines.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <cstdio>
#include <functional>
#include <map>
#include <memory>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "defined_name.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "excel_profile.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/pivot_cache_bridge.h"
#include "io/xlsb/pivot_cache_ids.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/retained_part_fingerprint.h"
#include "io/xlsb/writer.h"
#include "merge_range.h"
#include "miniz.h"
#include "passthrough_part.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_table.h"
#include "sheet.h"
#include "sheet_metadata.h"
#include "support/xlsb_package_validator.h"
#include "support/xlsx_package_validator.h"
#include "table.h"
#include "utils/error.h"
#include "utils/structured_log.h"
#include "value.h"
#include "workbook.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon {
namespace {

std::vector<std::uint8_t> ReadFileBytes(const std::string& path) {
  std::vector<std::uint8_t> out;
  FILE* file = std::fopen(path.c_str(), "rb");
  if (file == nullptr) {
    ADD_FAILURE() << "could not open fixture: " << path;
    return out;
  }
  std::fseek(file, 0, SEEK_END);
  const long size = std::ftell(file);
  std::fseek(file, 0, SEEK_SET);
  if (size > 0) {
    out.resize(static_cast<std::size_t>(size));
    if (std::fread(out.data(), 1, out.size(), file) != out.size()) {
      out.clear();
    }
  }
  std::fclose(file);
  return out;
}

std::string ExcelFixture(std::string_view relative) {
  return std::string(FORMULON_FIXTURES_DIR) + "/excel/" + std::string(relative);
}

/// An Excel-saved .xlsx under the ja-JP profile it was laid out in.
Workbook LoadXlsx(std::string_view relative) {
  const std::vector<std::uint8_t> bytes = ReadFileBytes(ExcelFixture(relative));
  auto read_or = io::read_ooxml(io::ByteSpan{bytes.data(), bytes.size()});
  EXPECT_TRUE(static_cast<bool>(read_or)) << relative << ": " << (read_or ? "" : read_or.error().message());
  if (!read_or) {
    return Workbook::create_empty();
  }
  Workbook wb = std::move(read_or.value().workbook);
  ExcelProfile profile;
  EXPECT_TRUE(parse_excel_profile_id("mac-365-ja_JP", &profile));
  wb.set_excel_profile(profile);
  return wb;
}

Workbook LoadXlsb(std::string_view relative) {
  const std::vector<std::uint8_t> bytes = ReadFileBytes(ExcelFixture(relative));
  auto read_or = io::xlsb::read_xlsb(io::ByteSpan{bytes.data(), bytes.size()});
  EXPECT_TRUE(static_cast<bool>(read_or)) << relative << ": " << (read_or ? "" : read_or.error().message());
  if (!read_or) {
    return Workbook::create_empty();
  }
  return std::move(read_or.value().workbook);
}

pivot::PivotTable* FirstPivot(Workbook& wb) {
  for (std::size_t s = 0; s < wb.sheet_count(); ++s) {
    if (!wb.sheet(s).pivot_tables().empty()) {
      return wb.sheet(s).mutable_pivot_tables().front().get();
    }
  }
  return nullptr;
}

/// The saved pivot table part and cache definition part of a one-pivot book.
struct SavedPivot {
  std::string table;
  std::string cache;
};

/// Every entry of a saved package by part name.
std::map<std::string, std::string> Entries(const std::vector<std::uint8_t>& archive) {
  std::map<std::string, std::string> out;
  mz_zip_archive reader{};
  if (mz_zip_reader_init_mem(&reader, archive.data(), archive.size(), 0) == MZ_FALSE) {
    ADD_FAILURE() << "mz_zip_reader_init_mem failed";
    return out;
  }
  for (mz_uint i = 0; i < mz_zip_reader_get_num_files(&reader); ++i) {
    char name[512] = {};
    if (mz_zip_reader_get_filename(&reader, i, name, sizeof(name)) == 0) {
      continue;
    }
    std::size_t size = 0;
    void* body = mz_zip_reader_extract_to_heap(&reader, i, &size, 0);
    if (body != nullptr) {
      out[name].assign(static_cast<const char*>(body), size);
      mz_free(body);
    }
  }
  mz_zip_reader_end(&reader);
  return out;
}

SavedPivot SaveXlsx(const Workbook& wb) {
  SavedPivot saved;
  auto bytes_or = io::write_ooxml(wb);
  EXPECT_TRUE(static_cast<bool>(bytes_or)) << (bytes_or ? "" : bytes_or.error().message());
  if (!bytes_or) {
    return saved;
  }
  for (const auto& [entry, body] : Entries(bytes_or.value())) {
    if (entry.rfind("xl/pivotTables/pivotTable", 0) == 0) {
      saved.table = body;
    } else if (entry.rfind("xl/pivotCache/pivotCacheDefinition", 0) == 0) {
      saved.cache = body;
    }
  }
  return saved;
}

bool Contains(const std::string& haystack, std::string_view needle) {
  return haystack.find(needle) != std::string::npos;
}

// Two row fields with Values below them on the rows, compact form.
constexpr std::string_view kValuesOnRows = "pivot_layout/ja_d8_two_rows_values_rows.xlsx";

TEST(PivotSaveItems, EditedTableSavesItsProjectedItemsWithoutRefreshOnLoad) {
  Workbook wb = LoadXlsx(kValuesOnRows);
  pivot::PivotTable* table = FirstPivot(wb);
  ASSERT_NE(table, nullptr);
  ASSERT_EQ(table->definition_source(), pivot::PivotDefinitionSource::kXlsx);
  const std::string row_items = table->raw_passthrough_after_row_fields();
  const std::string col_items = table->raw_col_items();
  ASSERT_TRUE(Contains(row_items, "<rowItems count=\"26\">")) << row_items;
  // An edit that leaves the report as Excel drew it: the lines must come back as read.
  table->mark_layout_dirty();
  const SavedPivot saved = SaveXlsx(wb);
  EXPECT_TRUE(Contains(saved.table, "</rowFields>" + row_items)) << saved.table;
  EXPECT_TRUE(Contains(saved.table, col_items)) << saved.table;
  EXPECT_FALSE(Contains(saved.cache, "refreshOnLoad=\"1\"")) << saved.cache;
}

TEST(PivotSaveItems, ProjectionPendingTableSavesNoItemsAndRefreshesOnLoad) {
  Workbook wb = LoadXlsx(kValuesOnRows);
  pivot::PivotTable* table = FirstPivot(wb);
  ASSERT_NE(table, nullptr);
  table->mark_layout_dirty();
  table->set_projection_pending(true);
  const SavedPivot saved = SaveXlsx(wb);
  EXPECT_FALSE(Contains(saved.table, "<rowItems")) << saved.table;
  EXPECT_FALSE(Contains(saved.table, "<colItems")) << saved.table;
  EXPECT_TRUE(Contains(saved.cache, " refreshOnLoad=\"1\"")) << saved.cache;
}

TEST(PivotSaveItems, RefusedShapeSavesNoItemsAndRefreshesOnLoad) {
  Workbook wb = LoadXlsx(kValuesOnRows);
  pivot::PivotTable* table = FirstPivot(wb);
  ASSERT_NE(table, nullptr);
  ASSERT_FALSE(table->fields().empty());
  // A row field whose outline form differs from the table's has no measured line encoding.
  table->mutable_fields()[0].passthrough_attrs.emplace_back("outline", "0");
  table->mark_layout_dirty();
  const SavedPivot saved = SaveXlsx(wb);
  EXPECT_FALSE(Contains(saved.table, "<rowItems")) << saved.table;
  EXPECT_FALSE(Contains(saved.table, "<colItems")) << saved.table;
  EXPECT_TRUE(Contains(saved.cache, " refreshOnLoad=\"1\"")) << saved.cache;
}

// The .xlsb reader decodes a definition whole, so an edited table read from .xlsb saves its projected lines as
// one read from .xlsx does.
TEST(PivotSaveItems, EditedXlsbReadTableSavesItsProjectedItemsWithoutRefreshOnLoad) {
  Workbook wb = LoadXlsb("xlsb_pivot_base.xlsb");
  pivot::PivotTable* table = FirstPivot(wb);
  ASSERT_NE(table, nullptr);
  ASSERT_EQ(table->definition_source(), pivot::PivotDefinitionSource::kXlsb);
  const std::string row_items = table->raw_passthrough_after_row_fields();
  const std::string col_items = table->raw_col_items();
  ASSERT_TRUE(Contains(row_items, "<rowItems")) << row_items;
  table->mark_layout_dirty();
  const SavedPivot saved = SaveXlsx(wb);
  EXPECT_TRUE(Contains(saved.table, "</rowFields>" + row_items)) << saved.table;
  EXPECT_TRUE(Contains(saved.table, col_items)) << saved.table;
  EXPECT_FALSE(Contains(saved.cache, "refreshOnLoad=\"1\"")) << saved.cache;
}

TEST(PivotSaveItems, UneditedXlsxTableSavesTheItemsItWasReadWith) {
  Workbook wb = LoadXlsx(kValuesOnRows);
  pivot::PivotTable* table = FirstPivot(wb);
  ASSERT_NE(table, nullptr);
  const std::string row_items = table->raw_passthrough_after_row_fields();
  const std::string col_items = table->raw_col_items();
  ASSERT_FALSE(row_items.empty());
  ASSERT_FALSE(col_items.empty());
  const SavedPivot saved = SaveXlsx(wb);
  EXPECT_TRUE(Contains(saved.table, "</rowFields>" + row_items)) << saved.table;
  EXPECT_TRUE(Contains(saved.table, col_items)) << saved.table;
  EXPECT_FALSE(Contains(saved.cache, "refreshOnLoad=\"1\"")) << saved.cache;
}

// Excel's file names the one cell of a report that has a page field alone.
TEST(PivotSaveItems, OneCellReportSavesItsCellAsTheLocation) {
  constexpr std::string_view kLocation = "<location ref=\"A3\" firstHeaderRow=\"0\"";
  const std::string from_xlsx = SaveXlsx(LoadXlsx("pivot_line_shapes/M6a_page_field_only.xlsx")).table;
  EXPECT_TRUE(Contains(from_xlsx, kLocation)) << from_xlsx;
  const std::string from_xlsb = SaveXlsx(LoadXlsb("pivot_line_shapes/M6a_page_field_only.xlsb")).table;
  EXPECT_TRUE(Contains(from_xlsb, kLocation)) << from_xlsb;
}

// Only a field on some table's axis carries shared items; Excel saves an off-axis text field with a bare
// `<sharedItems/>` and its values inline in the records, and a save keeps that shape.
TEST(PivotSaveItems, OffAxisTextFieldKeepsABareSharedItemsAndInlineRecords) {
  Workbook wb = LoadXlsx("pivot_autosort/as1.xlsx");
  ASSERT_NE(FirstPivot(wb), nullptr);
  auto bytes_or = io::write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message();
  std::string cache;
  std::string records;
  for (const auto& [entry, body] : Entries(bytes_or.value())) {
    if (entry.rfind("xl/pivotCache/pivotCacheDefinition", 0) == 0) {
      cache = body;
    } else if (entry.rfind("xl/pivotCache/pivotCacheRecords", 0) == 0) {
      records = body;
    }
  }
  EXPECT_TRUE(Contains(cache, "<cacheField name=\"Product\" numFmtId=\"0\"><sharedItems/></cacheField>")) << cache;
  EXPECT_TRUE(Contains(records, "<r><x v=\"3\"/><s v=\"Pear\"/><n v=\"7\"/><n v=\"2\"/></r>")) << records;
}

TEST(PivotSaveItems, UneditedXlsbPivotKeepsItsRetainedPartFingerprint) {
  Workbook wb = LoadXlsb("xlsb_pivot_base.xlsb");
  std::size_t checked = 0;
  for (const PassthroughPart& part : wb.passthrough_parts()) {
    if (part.retained_origin != PassthroughPart::RetainedOrigin::kPivotTable) {
      continue;
    }
    ++checked;
    ASSERT_TRUE(part.model_fingerprint.has_value()) << part.path;
    EXPECT_EQ(io::xlsb::current_retained_part_fingerprint(wb, part), part.model_fingerprint) << part.path;
  }
  EXPECT_EQ(checked, 1U);
  auto saved = io::xlsb::write_xlsb_with_result(wb);
  EXPECT_TRUE(static_cast<bool>(saved)) << (saved ? "" : saved.error().message());
}

// Excel saves a cache holding rich values with its records in a richPivotRecords part (pivotCacheRecords schema)
// that the definition's richInfo extension names as rId1, with no root r:id and invalid="1". The records read from
// that part and are written back in the same shape.
TEST(PivotSaveItems, RichPivotRecordsAreReadAndWrittenBackInExcelsShape) {
  for (const std::string_view book : {"pivot_rich_records/r02_en_US.xlsx", "pivot_rich_records/r07_ja_JP.xlsx"}) {
    SCOPED_TRACE(book);
    const std::map<std::string, std::string> excel = Entries(ReadFileBytes(ExcelFixture(book)));
    const std::string& excel_records = excel.at("xl/pivotCache/richPivotRecords1.xml");
    Workbook wb = LoadXlsx(book);
    ASSERT_EQ(wb.pivot_caches().size(), 1U);
    EXPECT_EQ(wb.pivot_caches().front()->records().size(), 4U);

    auto bytes_or = io::write_ooxml(wb);
    ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message();
    const std::map<std::string, std::string> saved = Entries(bytes_or.value());
    EXPECT_EQ(saved.count("xl/pivotCache/pivotCacheRecords1.xml"), 0U);
    ASSERT_EQ(saved.count("xl/pivotCache/richPivotRecords1.xml"), 1U);
    const std::string& records = saved.at("xl/pivotCache/richPivotRecords1.xml");
    const std::string_view kRows = "<r>";
    ASSERT_NE(records.find(kRows), std::string::npos) << records;
    EXPECT_EQ(records.substr(records.find(kRows)), excel_records.substr(excel_records.find(kRows)));

    const std::string& rels = saved.at("xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels");
    EXPECT_TRUE(Contains(rels,
                         "Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
                         "richPivotRecords\" Target=\"richPivotRecords1.xml\""))
        << rels;
    EXPECT_TRUE(Contains(saved.at("[Content_Types].xml"),
                         "<Override PartName=\"/xl/pivotCache/richPivotRecords1.xml\" ContentType=\"application/"
                         "vnd.openxmlformats-officedocument.spreadsheetml.richPivotRecords+xml\"/>"));
    const std::string& definition = saved.at("xl/pivotCache/pivotCacheDefinition1.xml");
    const std::string root = definition.substr(0, definition.find('>', definition.find("<pivotCacheDefinition")));
    EXPECT_FALSE(Contains(root, " r:id=")) << root;
    EXPECT_TRUE(Contains(root, " invalid=\"1\"")) << root;
    EXPECT_TRUE(Contains(definition, "<xprd:richInfo pivotCacheGuid=")) << definition;

    auto reread = io::read_ooxml(io::ByteSpan{bytes_or.value().data(), bytes_or.value().size()});
    ASSERT_TRUE(static_cast<bool>(reread)) << reread.error().message();
    ASSERT_EQ(reread.value().workbook.pivot_caches().size(), 1U);
    EXPECT_EQ(reread.value().workbook.pivot_caches().front()->records().size(), 4U);
  }
}

/// The `<extLst>` of the first cache definition of a saved `.xlsx` package.
std::string CacheExtensions(const std::map<std::string, std::string>& package) {
  const auto part = package.find("xl/pivotCache/pivotCacheDefinition1.xml");
  if (part == package.end()) {
    ADD_FAILURE() << "no cache definition";
    return {};
  }
  const std::string& xml = part->second;
  const std::size_t begin = xml.rfind("<extLst>");
  return begin == std::string::npos ? std::string() : xml.substr(begin, xml.find("</extLst>", begin) - begin);
}

// Excel 16.118's untouched re-save of an older Excel save lists Autorefresh after the x14 cache extension and before
// dataSourceClean; the .xlsx save of the older file, from either format, writes the same extension list.
TEST(PivotSaveItems, OlderCacheSavesExcel16118sAutorefreshExtension) {
  const struct {
    const char* resaved;
    const char* older;
  } kCases[] = {
      {"xlsb_parity/pivot/autorefresh/source_control_range.xlsx", "xlsb_parity/pivot/source/source_control_range.xlsx"},
      {"xlsb_parity/pivot/autorefresh/source_workbook_name.xlsx", "xlsb_parity/pivot/source/source_workbook_name.xlsx"},
      {"xlsb_parity/pivot/autorefresh/x14_fill_down.xlsx", "xlsb_parity/pivot/x14_fill_down.xlsx"},
      {"xlsb_parity/pivot/autorefresh/x14_show_as.xlsx", "xlsb_parity/pivot/x14_show_as.xlsb"},
      {"xlsb_parity/pivot/autorefresh/e_shared_cache.xlsx", "xlsb_parity/pivot/api_built/e_shared_cache.xlsb"}};
  for (const auto& c : kCases) {
    SCOPED_TRACE(c.older);
    const std::string expected = CacheExtensions(Entries(ReadFileBytes(ExcelFixture(c.resaved))));
    ASSERT_NE(expected.find("<xxpvi:lastRefreshFeature>Autorefresh</xxpvi:lastRefreshFeature>"), std::string::npos)
        << expected;
    const std::string_view older(c.older);
    Workbook wb = older.substr(older.size() - 5) == ".xlsb" ? LoadXlsb(older) : LoadXlsx(older);
    auto bytes_or = io::write_ooxml(wb);
    ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message();
    EXPECT_EQ(CacheExtensions(Entries(bytes_or.value())), expected);
  }
}

/// `entries` packed back into an archive.
std::vector<std::uint8_t> Pack(const std::map<std::string, std::string>& entries) {
  mz_zip_archive writer{};
  EXPECT_NE(mz_zip_writer_init_heap(&writer, 0, 4096), MZ_FALSE);
  for (const auto& [name, body] : entries) {
    EXPECT_NE(mz_zip_writer_add_mem(&writer, name.c_str(), body.data(), body.size(),
                                    static_cast<mz_uint>(MZ_DEFAULT_COMPRESSION)),
              MZ_FALSE);
  }
  void* archive = nullptr;
  std::size_t size = 0;
  EXPECT_NE(mz_zip_writer_finalize_heap_archive(&writer, &archive, &size), MZ_FALSE);
  mz_zip_writer_end(&writer);
  std::vector<std::uint8_t> out(static_cast<const std::uint8_t*>(archive),
                                static_cast<const std::uint8_t*>(archive) + size);
  mz_free(archive);
  return out;
}

// A cache drawing on an external data connection loads with the pivot that uses it, saves its source as read, and
// refuses refresh rather than the whole book.
TEST(PivotSaveItems, ExternalSourceCacheLoadsSavesAsReadAndRefusesRefresh) {
  constexpr std::string_view kWorksheetSource =
      "<cacheSource type=\"worksheet\"><worksheetSource ref=\"A1:B5\" sheet=\"Sheet1\"/></cacheSource>";
  constexpr std::string_view kExternalSource = "<cacheSource type=\"external\" connectionId=\"1\"/>";
  std::map<std::string, std::string> entries = Entries(ReadFileBytes(ExcelFixture("pivot_blank_item.xlsx")));
  std::string& definition = entries["xl/pivotCache/pivotCacheDefinition1.xml"];
  const std::size_t at = definition.find(kWorksheetSource);
  ASSERT_NE(at, std::string::npos) << definition;
  definition.replace(at, kWorksheetSource.size(), kExternalSource);
  const std::vector<std::uint8_t> package = Pack(entries);

  auto read_or = io::read_ooxml(io::ByteSpan{package.data(), package.size()});
  ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message();
  Workbook wb = std::move(read_or.value().workbook);
  ASSERT_NE(FirstPivot(wb), nullptr);
  ASSERT_EQ(wb.pivot_caches().size(), 1U);

  const auto refreshed = wb.refresh_pivot_cache(wb.pivot_caches().front()->cache_id(), eval::default_registry());
  ASSERT_FALSE(refreshed.has_value());
  EXPECT_EQ(refreshed.error().code, FormulonErrorCode::kPreconditionFailed);

  const SavedPivot saved = SaveXlsx(wb);
  EXPECT_TRUE(Contains(saved.cache, kExternalSource)) << saved.cache;
  EXPECT_FALSE(saved.table.empty());
}

constexpr const char* kTablePart = "xl/pivotTables/pivotTable1.xml";
constexpr const char* kTableRels = "xl/pivotTables/_rels/pivotTable1.xml.rels";
constexpr const char* kDefinitionPart = "xl/pivotCache/pivotCacheDefinition1.xml";
constexpr const char* kDefinitionRels = "xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels";
constexpr const char* kRecordsPart = "xl/pivotCache/pivotCacheRecords1.xml";
constexpr std::string_view kRelPivotTableType =
    "Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable\"";
constexpr std::string_view kRelPivotCacheType =
    "Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition\"";

/// Replaces the first `from` in `entries[part]` with `to`; false when `from` is absent.
bool ReplaceIn(std::map<std::string, std::string>& entries, const std::string& part, std::string_view from,
               std::string_view to) {
  std::string& body = entries[part];
  const std::size_t at = body.find(from);
  if (at == std::string::npos) {
    return false;
  }
  body.replace(at, from.size(), to);
  return true;
}

/// The value of attribute `name` on the element that holds `anchor` in `xml`, or empty.
std::string AttrAfter(const std::string& xml, std::string_view anchor, std::string_view name) {
  const std::size_t element = xml.find(anchor);
  if (element == std::string::npos) {
    return {};
  }
  const std::size_t close = xml.find('>', element);
  const std::string key = " " + std::string(name) + "=\"";
  const std::size_t begin = xml.rfind('<', element);
  const std::size_t at = xml.find(key, begin);
  if (at == std::string::npos || at > close) {
    return {};
  }
  const std::size_t value = at + key.size();
  return xml.substr(value, xml.find('"', value) - value);
}

/// The fixture's pivot group copied as a second group: parts numbered 2, cache id 13, anchored at D3:E7.
bool AddSecondPivotGroup(std::map<std::string, std::string>& entries) {
  std::string table = entries[kTablePart];
  for (const auto& [from, to] : {std::pair<std::string_view, std::string_view>{" cacheId=\"12\"", " cacheId=\"13\""},
                                 {"<location ref=\"A3:B7\"", "<location ref=\"D3:E7\""}}) {
    const std::size_t at = table.find(from);
    if (at == std::string::npos) {
      return false;
    }
    table.replace(at, from.size(), to);
  }
  // The copy is renamed so the sheet holds two distinct pivot names.
  const std::size_t root = table.find("<pivotTableDefinition");
  const std::size_t name = table.find(" name=\"", root);
  if (root == std::string::npos || name == std::string::npos) {
    return false;
  }
  const std::size_t value = name + 7U;
  table.replace(value, table.find('"', value) - value, "PivotCopy");
  entries["xl/pivotTables/pivotTable2.xml"] = table;
  entries["xl/pivotTables/_rels/pivotTable2.xml.rels"] = entries[kTableRels];
  entries["xl/pivotCache/pivotCacheDefinition2.xml"] = entries[kDefinitionPart];
  entries["xl/pivotCache/_rels/pivotCacheDefinition2.xml.rels"] = entries[kDefinitionRels];
  entries["xl/pivotCache/pivotCacheRecords2.xml"] = entries[kRecordsPart];
  return ReplaceIn(entries, "xl/pivotTables/_rels/pivotTable2.xml.rels", "pivotCacheDefinition1.xml",
                   "pivotCacheDefinition2.xml") &&
         ReplaceIn(entries, "xl/pivotCache/_rels/pivotCacheDefinition2.xml.rels", "pivotCacheRecords1.xml",
                   "pivotCacheRecords2.xml") &&
         ReplaceIn(entries, "[Content_Types].xml", "</Types>",
                   "<Override PartName=\"/xl/pivotTables/pivotTable2.xml\" "
                   "ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml\"/>"
                   "<Override PartName=\"/xl/pivotCache/pivotCacheDefinition2.xml\" "
                   "ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml."
                   "pivotCacheDefinition+xml\"/>"
                   "<Override PartName=\"/xl/pivotCache/pivotCacheRecords2.xml\" "
                   "ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml."
                   "pivotCacheRecords+xml\"/></Types>") &&
         ReplaceIn(entries, "xl/_rels/workbook.xml.rels", "</Relationships>",
                   "<Relationship Id=\"rId7\" " + std::string(kRelPivotCacheType) +
                       " Target=\"pivotCache/pivotCacheDefinition2.xml\"/></Relationships>") &&
         ReplaceIn(entries, "xl/workbook.xml", "</pivotCaches>",
                   "<pivotCache cacheId=\"13\" r:id=\"rId7\"/></pivotCaches>") &&
         ReplaceIn(entries, "xl/worksheets/_rels/sheet1.xml.rels", "</Relationships>",
                   "<Relationship Id=\"rId2\" " + std::string(kRelPivotTableType) +
                       " Target=\"../pivotTables/pivotTable2.xml\"/></Relationships>");
}

/// One way to spoil the content of a part of the fixture's pivot group.
struct PivotCorruption {
  const char* what;
  const char* part;
  const char* from;
  const char* to;
};

constexpr PivotCorruption kPivotCorruptions[] = {
    {"malformed table XML", kTablePart, "<location ", "<location<"},
    {"table without a location", kTablePart,
     "<location ref=\"A3:B7\" firstHeaderRow=\"1\" firstDataRow=\"1\" firstDataCol=\"1\"/>", ""},
    {"table item index not a number", kTablePart, "<item x=\"0\"/>", "<item x=\"abc\"/>"},
    {"malformed cache definition", kDefinitionPart, "<cacheFields ", "<cacheFields<"},
    {"cache definition number not a number", kDefinitionPart, "<s v=\"South\"/>", "<n v=\"abc\"/>"},
};

/// Checks that `written` carries the source group's parts unchanged and still relates and lists them.
void ExpectSourceGroupKept(const std::map<std::string, std::string>& source,
                           const std::map<std::string, std::string>& written) {
  for (const char* part : {kTablePart, kTableRels, kDefinitionPart, kDefinitionRels, kRecordsPart}) {
    const auto it = written.find(part);
    ASSERT_NE(it, written.end()) << part;
    EXPECT_EQ(it->second, source.at(part)) << part;
  }
  const std::string& sheet_rels = written.at("xl/worksheets/_rels/sheet1.xml.rels");
  EXPECT_EQ(AttrAfter(sheet_rels, "Target=\"../pivotTables/pivotTable1.xml\"", "Type"),
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable")
      << sheet_rels;
  const std::string rid = AttrAfter(written.at("xl/workbook.xml"), "<pivotCache cacheId=\"12\"", "r:id");
  ASSERT_FALSE(rid.empty()) << written.at("xl/workbook.xml");
  const std::string& book_rels = written.at("xl/_rels/workbook.xml.rels");
  EXPECT_EQ(AttrAfter(book_rels, "Id=\"" + rid + "\"", "Target"), "pivotCache/pivotCacheDefinition1.xml") << book_rels;
  EXPECT_TRUE(Contains(book_rels, kRelPivotCacheType)) << book_rels;
  EXPECT_TRUE(Contains(written.at("[Content_Types].xml"), "PartName=\"/xl/pivotTables/pivotTable1.xml\""));
}

// A pivot group whose part content cannot be read is left unmodelled and kept as read, and the book loads.
TEST(PivotSaveItems, UnreadablePivotGroupLoadsUnmodelledAndSavesAsRead) {
  const std::map<std::string, std::string> fixture = Entries(ReadFileBytes(ExcelFixture("pivot_blank_item.xlsx")));
  const std::vector<std::uint8_t> clean = Pack(fixture);
  auto baseline = io::read_ooxml(io::ByteSpan{clean.data(), clean.size()});
  ASSERT_TRUE(static_cast<bool>(baseline)) << baseline.error().message();
  for (const PivotCorruption& c : kPivotCorruptions) {
    SCOPED_TRACE(c.what);
    std::map<std::string, std::string> entries = fixture;
    ASSERT_TRUE(ReplaceIn(entries, c.part, c.from, c.to));
    const std::vector<std::uint8_t> package = Pack(entries);
    auto read_or = io::read_ooxml(io::ByteSpan{package.data(), package.size()});
    ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message();
    EXPECT_EQ(read_or.value().diagnostics.skipped_feature_count,
              baseline.value().diagnostics.skipped_feature_count + 2U);
    Workbook wb = std::move(read_or.value().workbook);
    EXPECT_EQ(FirstPivot(wb), nullptr);
    EXPECT_TRUE(wb.pivot_caches().empty());
    ASSERT_EQ(wb.sheet_count(), 2U);
    const Cell* header = wb.sheet(1).cell_at(0, 0);
    ASSERT_NE(header, nullptr);
    EXPECT_EQ(header->cached_value.as_text(), "Region");
    EXPECT_NE(wb.sheet(0).cell_at(2, 0), nullptr);

    auto bytes_or = io::write_ooxml(wb);
    ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message();
    const std::map<std::string, std::string> written = Entries(bytes_or.value());
    ExpectSourceGroupKept(entries, written);

    // The saved book loads again, the group still unmodelled.
    auto again = io::read_ooxml(io::ByteSpan{bytes_or.value().data(), bytes_or.value().size()});
    ASSERT_TRUE(static_cast<bool>(again)) << again.error().message();
    EXPECT_TRUE(again.value().workbook.pivot_caches().empty());
  }
}

// An unreadable group costs only itself: a second group stays modelled and is written clear of the kept parts.
TEST(PivotSaveItems, UnreadablePivotGroupLeavesAnotherGroupModelled) {
  std::map<std::string, std::string> entries = Entries(ReadFileBytes(ExcelFixture("pivot_blank_item.xlsx")));
  ASSERT_TRUE(AddSecondPivotGroup(entries));
  ASSERT_TRUE(ReplaceIn(entries, kTablePart, "<location ", "<location<"));
  const std::vector<std::uint8_t> package = Pack(entries);
  auto read_or = io::read_ooxml(io::ByteSpan{package.data(), package.size()});
  ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message();
  Workbook wb = std::move(read_or.value().workbook);
  ASSERT_EQ(wb.pivot_caches().size(), 1U);
  EXPECT_EQ(wb.pivot_caches().front()->cache_id(), 13U);
  ASSERT_EQ(wb.sheet(0).pivot_tables().size(), 1U);
  EXPECT_EQ(wb.sheet(0).pivot_tables().front()->pivot_cache_id(), 13U);

  auto bytes_or = io::write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message();
  const std::map<std::string, std::string> written = Entries(bytes_or.value());
  ExpectSourceGroupKept(entries, written);
  EXPECT_FALSE(AttrAfter(written.at("xl/workbook.xml"), "<pivotCache cacheId=\"13\"", "r:id").empty());
  std::size_t tables = 0;
  std::size_t definitions = 0;
  for (const auto& [name, body] : written) {
    tables += name.rfind("xl/pivotTables/pivotTable", 0) == 0 ? 1U : 0U;
    definitions += name.rfind("xl/pivotCache/pivotCacheDefinition", 0) == 0 ? 1U : 0U;
  }
  EXPECT_EQ(tables, 2U);
  EXPECT_EQ(definitions, 2U);

  auto again = io::read_ooxml(io::ByteSpan{bytes_or.value().data(), bytes_or.value().size()});
  ASSERT_TRUE(static_cast<bool>(again)) << again.error().message();
  ASSERT_EQ(again.value().workbook.pivot_caches().size(), 1U);
  EXPECT_EQ(again.value().workbook.pivot_caches().front()->cache_id(), 13U);
  EXPECT_EQ(again.value().workbook.sheet(0).pivot_tables().size(), 1U);
}

// An .xlsb save leaves an unmodelled .xlsx pivot group out, counted as deferred, rather than writing XML parts.
TEST(PivotSaveItems, UnreadablePivotGroupIsLeftOutOfAnXlsbSave) {
  std::map<std::string, std::string> entries = Entries(ReadFileBytes(ExcelFixture("pivot_blank_item.xlsx")));
  ASSERT_TRUE(ReplaceIn(entries, kDefinitionPart, "<cacheFields ", "<cacheFields<"));
  const std::vector<std::uint8_t> package = Pack(entries);
  auto read_or = io::read_ooxml(io::ByteSpan{package.data(), package.size()});
  ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message();
  auto saved = io::xlsb::write_xlsb_with_result(read_or.value().workbook);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  EXPECT_GE(saved.value().diagnostics.deferred_feature_count, 2U);
  EXPECT_EQ(saved.value().diagnostics.dropped_relationship_count, 0U);
  for (const auto& [name, body] : Entries(saved.value().bytes)) {
    EXPECT_NE(name.rfind("xl/pivot", 0), 0U) << name;
    EXPECT_FALSE(Contains(body, "pivotTable+xml")) << name;
  }
  auto reread = io::xlsb::read_xlsb(io::ByteSpan{saved.value().bytes.data(), saved.value().bytes.size()});
  ASSERT_TRUE(static_cast<bool>(reread)) << reread.error().message();
}

constexpr const char* kGroupParts[] = {kTablePart, kTableRels, kDefinitionPart, kDefinitionRels, kRecordsPart};
constexpr std::string_view kXlsbPivotFixture = "xlsb_pivot_twins/A1_ja_d10_tabular_two_rows.xlsb";
constexpr const char* kXlsbTablePart = "xl/pivotTables/pivotTable1.bin";
constexpr const char* kXlsbGroupParts[] = {
    kXlsbTablePart, "xl/pivotTables/_rels/pivotTable1.bin.rels", "xl/pivotCache/pivotCacheDefinition1.bin",
    "xl/pivotCache/_rels/pivotCacheDefinition1.bin.rels", "xl/pivotCache/pivotCacheRecords1.bin"};

/// The .xlsx fixture with its one pivot group made unreadable, so the group loads unmodelled.
std::map<std::string, std::string> UnmodelledGroupSource() {
  std::map<std::string, std::string> entries = Entries(ReadFileBytes(ExcelFixture("pivot_blank_item.xlsx")));
  EXPECT_TRUE(ReplaceIn(entries, kTablePart, "<location ", "<location<"));
  return entries;
}

/// The .xlsb fixture with its one pivot table part made unreadable, so the group loads unmodelled.
std::map<std::string, std::string> UnmodelledXlsbGroupSource() {
  std::map<std::string, std::string> entries = Entries(ReadFileBytes(ExcelFixture(kXlsbPivotFixture)));
  EXPECT_EQ(entries.count(kXlsbTablePart), 1U);
  entries[kXlsbTablePart] = std::string(2, '\0');
  return entries;
}

Workbook ReadXlsxEntries(const std::map<std::string, std::string>& entries) {
  const std::vector<std::uint8_t> package = Pack(entries);
  auto read_or = io::read_ooxml(io::ByteSpan{package.data(), package.size()});
  EXPECT_TRUE(static_cast<bool>(read_or)) << (read_or ? "" : read_or.error().message());
  return read_or ? std::move(read_or.value().workbook) : Workbook::create_empty();
}

Workbook ReadXlsbEntries(const std::map<std::string, std::string>& entries) {
  const std::vector<std::uint8_t> package = Pack(entries);
  auto read_or = io::xlsb::read_xlsb(io::ByteSpan{package.data(), package.size()});
  EXPECT_TRUE(static_cast<bool>(read_or)) << (read_or ? "" : read_or.error().message());
  return read_or ? std::move(read_or.value().workbook) : Workbook::create_empty();
}

const PassthroughPart* FindPassthrough(const Workbook& wb, std::string_view path) {
  for (const PassthroughPart& part : wb.passthrough_parts()) {
    if (part.path == path) {
      return &part;
    }
  }
  return nullptr;
}

io::ByteSpan SpanOf(const std::vector<std::uint8_t>& bytes) {
  return io::ByteSpan{bytes.data(), bytes.size()};
}

constexpr PivotCorruption kRecordsCorruptions[] = {
    {"malformed cache records", kRecordsPart, "<n v=\"100\"/>", "<n v=\"100\">"},
    {"cache records boolean not a boolean", kRecordsPart, "<n v=\"100\"/>", "<b v=\"maybe\"/>"},
};

/// The records part a save writes for `wb`, or empty.
std::string SavedRecords(const Workbook& wb) {
  auto bytes_or = io::write_ooxml(wb);
  EXPECT_TRUE(static_cast<bool>(bytes_or)) << (bytes_or ? "" : bytes_or.error().message());
  if (!bytes_or) {
    return {};
  }
  const std::map<std::string, std::string> written = Entries(bytes_or.value());
  const auto it = written.find(kRecordsPart);
  return it == written.end() ? std::string() : it->second;
}

// A records part that cannot be read keeps the table and definition modelled: the cache holds no records, the
// report stays as drawn, a save writes the part back as read, and a refresh rebuilds the records from the source.
TEST(PivotSaveItems, UnreadableRecordsKeepTheGroupModelledAndSaveAsRead) {
  const std::map<std::string, std::string> fixture = Entries(ReadFileBytes(ExcelFixture("pivot_blank_item.xlsx")));
  const Workbook as_read = ReadXlsxEntries(fixture);
  Workbook clean = ReadXlsxEntries(fixture);
  ASSERT_EQ(clean.pivot_caches().size(), 1U);
  const std::size_t record_count = clean.pivot_caches().front()->records().size();
  const std::uint32_t cache_id = clean.pivot_caches().front()->cache_id();
  ASSERT_TRUE(clean.refresh_pivot_cache(cache_id, eval::default_registry()).has_value());
  const std::string refreshed_records = SavedRecords(clean);
  ASSERT_FALSE(refreshed_records.empty());
  const std::vector<std::uint8_t> clean_package = Pack(fixture);
  auto baseline = io::read_ooxml(io::ByteSpan{clean_package.data(), clean_package.size()});
  ASSERT_TRUE(static_cast<bool>(baseline)) << baseline.error().message();

  for (const PivotCorruption& c : kRecordsCorruptions) {
    SCOPED_TRACE(c.what);
    std::map<std::string, std::string> entries = fixture;
    ASSERT_TRUE(ReplaceIn(entries, c.part, c.from, c.to));
    const std::vector<std::uint8_t> package = Pack(entries);
    auto read_or = io::read_ooxml(io::ByteSpan{package.data(), package.size()});
    ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message();
    EXPECT_EQ(read_or.value().diagnostics.skipped_feature_count,
              baseline.value().diagnostics.skipped_feature_count + 1U);
    Workbook wb = std::move(read_or.value().workbook);
    EXPECT_TRUE(wb.unmodelled_pivot_caches().empty());
    ASSERT_EQ(wb.pivot_caches().size(), 1U);
    const pivot::PivotCache& cache = *wb.pivot_caches().front();
    EXPECT_TRUE(cache.records_invalid());
    EXPECT_TRUE(cache.records().empty());
    EXPECT_EQ(cache.unread_records_xml(), entries.at(kRecordsPart));
    EXPECT_EQ(cache.record_count_to_save(), record_count);
    ASSERT_NE(FirstPivot(wb), nullptr);
    EXPECT_FALSE(wb.check_show_pivot_details(0, 0).has_value());
    for (std::uint32_t row = 2; row < 7; ++row) {
      const Cell* drawn = wb.sheet(0).cell_at(row, 0);
      const Cell* clean_drawn = as_read.sheet(0).cell_at(row, 0);
      ASSERT_NE(drawn, nullptr) << row;
      ASSERT_NE(clean_drawn, nullptr) << row;
      EXPECT_EQ(drawn->cached_value, clean_drawn->cached_value) << row;
    }

    auto bytes_or = io::write_ooxml(wb);
    ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message();
    const std::map<std::string, std::string> written = Entries(bytes_or.value());
    ASSERT_EQ(written.count(kRecordsPart), 1U);
    EXPECT_EQ(written.at(kRecordsPart), entries.at(kRecordsPart));
    EXPECT_FALSE(AttrAfter(written.at(kDefinitionPart), "<pivotCacheDefinition", "r:id").empty());
    EXPECT_EQ(AttrAfter(written.at(kDefinitionPart), "<pivotCacheDefinition", "recordCount"),
              AttrAfter(entries.at(kDefinitionPart), "<pivotCacheDefinition", "recordCount"));
    EXPECT_FALSE(Contains(written.at(kDefinitionPart), " invalid=")) << written.at(kDefinitionPart);
    const std::vector<std::string> findings = test::ValidateXlsxPackage(SpanOf(bytes_or.value()));
    EXPECT_TRUE(findings.empty()) << findings.front();

    // The saved book loads into the same state.
    auto again = io::read_ooxml(io::ByteSpan{bytes_or.value().data(), bytes_or.value().size()});
    ASSERT_TRUE(static_cast<bool>(again)) << again.error().message();
    ASSERT_EQ(again.value().workbook.pivot_caches().size(), 1U);
    EXPECT_EQ(again.value().workbook.pivot_caches().front()->unread_records_xml(), entries.at(kRecordsPart));

    // An .xlsb save cannot carry XML records: the cache is written with its records invalid.
    auto xlsb = io::xlsb::write_xlsb_with_result(wb);
    ASSERT_TRUE(static_cast<bool>(xlsb)) << xlsb.error().message();
    auto xlsb_again = io::xlsb::read_xlsb(io::ByteSpan{xlsb.value().bytes.data(), xlsb.value().bytes.size()});
    ASSERT_TRUE(static_cast<bool>(xlsb_again)) << xlsb_again.error().message();
    ASSERT_EQ(xlsb_again.value().workbook.pivot_caches().size(), 1U);
    EXPECT_TRUE(xlsb_again.value().workbook.pivot_caches().front()->records_invalid());
    EXPECT_TRUE(xlsb_again.value().workbook.pivot_caches().front()->unread_records_xml().empty());

    // A refresh reads the source again; the records it writes are the clean book's refreshed records.
    ASSERT_TRUE(wb.refresh_pivot_cache(cache_id, eval::default_registry()).has_value());
    ASSERT_EQ(wb.pivot_caches().size(), 1U);
    EXPECT_FALSE(wb.pivot_caches().front()->records_invalid());
    EXPECT_TRUE(wb.pivot_caches().front()->unread_records_xml().empty());
    EXPECT_EQ(wb.pivot_caches().front()->records().size(), record_count);
    EXPECT_EQ(SavedRecords(wb), refreshed_records);
  }
}

// Before any refresh, GETPIVOTDATA and a plain reference into a report whose records cannot be read, or were not
// saved, answer what the report shows, as they do on the clean book.
/// The record boundaries of an .xlsb stream: each record's start offset, then the stream size.
std::vector<std::size_t> XlsbRecordStarts(const std::string& stream) {
  std::vector<std::size_t> starts;
  std::size_t at = 0;
  const auto varint = [&stream, &at](int max_bytes) {
    std::size_t value = 0;
    for (int i = 0, shift = 0; i < max_bytes && at < stream.size(); ++i, shift += 7) {
      const auto byte = static_cast<std::uint8_t>(stream[at++]);
      value |= static_cast<std::size_t>(byte & 0x7FU) << shift;
      if ((byte & 0x80U) == 0U) {
        break;
      }
    }
    return value;
  };
  while (at < stream.size()) {
    starts.push_back(at);
    varint(2);
    at += varint(4);
  }
  starts.push_back(stream.size());
  return starts;
}

// An .xlsb records stream that does not read keeps the table and definition modelled: the cache holds no records,
// the report stays as drawn, an .xlsb save writes the stream back byte for byte with the definition the clean book
// saves, and a refresh rebuilds the records from the source.
TEST(PivotSaveItems, UnreadableXlsbRecordsKeepTheGroupModelledAndSaveAsRead) {
  constexpr const char* kXlsbDefinition = "xl/pivotCache/pivotCacheDefinition1.bin";
  constexpr const char* kXlsbRecords = "xl/pivotCache/pivotCacheRecords1.bin";
  const std::map<std::string, std::string> fixture =
      Entries(ReadFileBytes(ExcelFixture("xlsb_pivot_twins/B01_base.xlsb")));
  ASSERT_EQ(fixture.count(kXlsbRecords), 1U);
  const std::string& stream = fixture.at(kXlsbRecords);
  const std::vector<std::size_t> starts = XlsbRecordStarts(stream);
  ASSERT_GT(starts.size(), 5U);
  ASSERT_EQ(starts.back(), stream.size());
  // Truncated: the stream ends before its fourth record. Overrun: the third record's size runs past the stream.
  std::map<std::string, std::string> truncated = fixture;
  truncated[kXlsbRecords] = stream.substr(0, starts[3]);
  std::map<std::string, std::string> overrun = fixture;
  ASSERT_EQ(starts[3] - starts[2], 2U + static_cast<std::uint8_t>(stream[starts[2] + 1U]));
  overrun[kXlsbRecords][starts[2] + 1U] = static_cast<char>(0x7F);

  const std::vector<std::uint8_t> clean_package = Pack(fixture);
  auto clean_or = io::xlsb::read_xlsb(SpanOf(clean_package));
  ASSERT_TRUE(static_cast<bool>(clean_or)) << clean_or.error().message();
  const Workbook& clean = clean_or.value().workbook;
  ASSERT_EQ(clean.pivot_caches().size(), 1U);
  const std::size_t record_count = clean.pivot_caches().front()->records().size();
  const std::uint32_t cache_id = clean.pivot_caches().front()->cache_id();
  auto clean_saved = io::xlsb::write_xlsb_with_result(clean);
  ASSERT_TRUE(static_cast<bool>(clean_saved)) << clean_saved.error().message();
  const std::map<std::string, std::string> clean_written = Entries(clean_saved.value().bytes);
  Workbook clean_refreshed = ReadXlsbEntries(fixture);
  ASSERT_TRUE(clean_refreshed.refresh_pivot_cache(cache_id, eval::default_registry()).has_value());
  auto refreshed_saved = io::xlsb::write_xlsb_with_result(clean_refreshed);
  ASSERT_TRUE(static_cast<bool>(refreshed_saved)) << refreshed_saved.error().message();
  const std::string refreshed_records = Entries(refreshed_saved.value().bytes).at(kXlsbRecords);

  const struct {
    const char* what;
    const std::map<std::string, std::string>* entries;
  } kCases[] = {{"truncated", &truncated}, {"overrun", &overrun}};
  for (const auto& c : kCases) {
    SCOPED_TRACE(c.what);
    const std::string& bad = c.entries->at(kXlsbRecords);
    const std::vector<std::uint8_t> package = Pack(*c.entries);
    auto read_or = io::xlsb::read_xlsb(SpanOf(package));
    ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message();
    EXPECT_EQ(read_or.value().skipped_feature_count, clean_or.value().skipped_feature_count + 1U);
    Workbook wb = std::move(read_or.value().workbook);
    EXPECT_TRUE(wb.unmodelled_pivot_caches().empty());
    ASSERT_EQ(wb.pivot_caches().size(), 1U);
    const pivot::PivotCache& cache = *wb.pivot_caches().front();
    EXPECT_TRUE(cache.records_invalid());
    EXPECT_TRUE(cache.records().empty());
    EXPECT_EQ(std::string(cache.unread_records_xlsb().begin(), cache.unread_records_xlsb().end()), bad);
    EXPECT_EQ(cache.record_count_to_save(), record_count);
    ASSERT_NE(FirstPivot(wb), nullptr);
    EXPECT_FALSE(wb.check_show_pivot_details(1, 0).has_value());
    for (std::uint32_t row = 0; row < 12; ++row) {
      for (std::uint32_t col = 0; col < 4; ++col) {
        const Cell* drawn = wb.sheet(1).cell_at(row, col);
        const Cell* clean_drawn = clean.sheet(1).cell_at(row, col);
        ASSERT_EQ(drawn == nullptr, clean_drawn == nullptr) << row << "," << col;
        if (drawn != nullptr) {
          EXPECT_EQ(drawn->cached_value, clean_drawn->cached_value) << row << "," << col;
        }
      }
    }

    // An .xlsb save writes the stream as read and the definition the clean book saves.
    auto saved = io::xlsb::write_xlsb_with_result(wb);
    ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
    const std::map<std::string, std::string> written = Entries(saved.value().bytes);
    ASSERT_EQ(written.count(kXlsbRecords), 1U);
    EXPECT_EQ(written.at(kXlsbRecords), bad);
    EXPECT_EQ(written.at(kXlsbDefinition), clean_written.at(kXlsbDefinition));
    const std::vector<std::string> findings = test::ValidateXlsbPackage(SpanOf(saved.value().bytes));
    EXPECT_TRUE(findings.empty()) << findings.front();

    // A definition the writer builds from the model names the stream and is the clean cache's.
    auto parts = io::xlsb::pivot_cache_to_xlsb(cache, {}, false, ExcelHost::kMac365, "rId1");
    auto clean_parts =
        io::xlsb::pivot_cache_to_xlsb(*clean.pivot_caches().front(), {}, false, ExcelHost::kMac365, "rId1");
    ASSERT_TRUE(static_cast<bool>(parts)) << parts.error().message();
    ASSERT_TRUE(static_cast<bool>(clean_parts)) << clean_parts.error().message();
    EXPECT_EQ(parts.value().definition, clean_parts.value().definition);
    EXPECT_EQ(std::string(parts.value().records.begin(), parts.value().records.end()), bad);

    // The saved book loads into the same state.
    auto again = io::xlsb::read_xlsb(SpanOf(saved.value().bytes));
    ASSERT_TRUE(static_cast<bool>(again)) << again.error().message();
    ASSERT_EQ(again.value().workbook.pivot_caches().size(), 1U);
    EXPECT_EQ(again.value().workbook.pivot_caches().front()->unread_records_xlsb(), cache.unread_records_xlsb());

    // An .xlsx save cannot carry binary records: the cache is written with its records invalid.
    auto xlsx = io::write_ooxml(wb);
    ASSERT_TRUE(static_cast<bool>(xlsx)) << xlsx.error().message();
    auto xlsx_again = io::read_ooxml(SpanOf(xlsx.value()));
    ASSERT_TRUE(static_cast<bool>(xlsx_again)) << xlsx_again.error().message();
    ASSERT_EQ(xlsx_again.value().workbook.pivot_caches().size(), 1U);
    EXPECT_TRUE(xlsx_again.value().workbook.pivot_caches().front()->records_invalid());
    EXPECT_TRUE(xlsx_again.value().workbook.pivot_caches().front()->unread_records_xml().empty());

    // A refresh reads the source again; the records it writes are the clean book's refreshed records.
    ASSERT_TRUE(wb.refresh_pivot_cache(cache_id, eval::default_registry()).has_value());
    ASSERT_EQ(wb.pivot_caches().size(), 1U);
    EXPECT_FALSE(wb.pivot_caches().front()->records_invalid());
    EXPECT_TRUE(wb.pivot_caches().front()->unread_records_xlsb().empty());
    EXPECT_EQ(wb.pivot_caches().front()->records().size(), record_count);
    auto after = io::xlsb::write_xlsb_with_result(wb);
    ASSERT_TRUE(static_cast<bool>(after)) << after.error().message();
    EXPECT_EQ(Entries(after.value().bytes).at(kXlsbRecords), refreshed_records);
  }
}

TEST(PivotSaveItems, ReportKeptAsDrawnAnswersGetPivotDataAsTheCleanBook) {
  const std::map<std::string, std::string> fixture =
      Entries(ReadFileBytes(ExcelFixture("xlsb_pivot_twins/B01_base.xlsx")));
  std::map<std::string, std::string> malformed = fixture;
  ASSERT_TRUE(ReplaceIn(malformed, kRecordsPart, "<n v=\"1\"/></r>", "<n v=\"1\"/>"));
  std::map<std::string, std::string> not_bool = fixture;
  ASSERT_TRUE(ReplaceIn(not_bool, kRecordsPart, "<n v=\"10\"/>", "<b v=\"7\"/>"));
  std::map<std::string, std::string> unsaved = fixture;
  ASSERT_TRUE(ReplaceIn(unsaved, kDefinitionPart, " r:id=\"rId1\"", " saveData=\"0\""));
  ASSERT_EQ(unsaved.erase(kRecordsPart), 1U);
  ASSERT_EQ(unsaved.erase("xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels"), 1U);
  ASSERT_TRUE(ReplaceIn(unsaved, "[Content_Types].xml",
                        "<Override PartName=\"/xl/pivotCache/pivotCacheRecords1.xml\" "
                        "ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml."
                        "pivotCacheRecords+xml\"/>",
                        ""));
  const struct {
    const char* what;
    const std::map<std::string, std::string>* entries;
    bool drawn;
  } kBooks[] = {{"clean", &fixture, false},
                {"malformed records", &malformed, true},
                {"records boolean not a boolean", &not_bool, true},
                {"saved without records", &unsaved, true}};
  const char* const kFormulas[] = {"=GETPIVOTDATA(\"Sum of Amt\",Sheet2!$A$3,\"Region\",\"East\")",
                                   "=GETPIVOTDATA(\"Sum of Qty\",Sheet2!$A$3)", "=Sheet2!B4"};
  const double kShown[] = {220.0, 30.0, 220.0};
  for (const auto& book : kBooks) {
    SCOPED_TRACE(book.what);
    Workbook wb = ReadXlsxEntries(*book.entries);
    ASSERT_EQ(wb.pivot_caches().size(), 1U);
    EXPECT_EQ(wb.pivot_caches().front()->records().empty(), book.drawn);
    for (std::uint32_t row = 0; row < 3U; ++row) {
      ASSERT_TRUE(wb.set_cell_formula(1, row, 7U, kFormulas[row]).has_value());
    }
    ASSERT_TRUE(wb.recalc(eval::default_registry()).has_value());
    for (std::uint32_t row = 0; row < 3U; ++row) {
      SCOPED_TRACE(kFormulas[row]);
      const Value got = wb.sheet(1).resolve_cell_value(row, 7U);
      ASSERT_TRUE(got.is_number());
      EXPECT_EQ(got.as_number(), kShown[row]);
    }
  }
}

/// Collects structured-log records while alive and restores the shipped configuration afterwards.
class LogCapture {
 public:
  LogCapture() {
    set_structured_log_sink(&Append, &records_);
    set_structured_log_min_level(StructuredLogLevel::kDebug);
  }
  ~LogCapture() {
    set_structured_log_sink(nullptr);
    set_structured_log_min_level(StructuredLogLevel::kOff);
  }
  LogCapture(const LogCapture&) = delete;
  LogCapture& operator=(const LogCapture&) = delete;
  const std::string& records() const { return records_; }

 private:
  static void Append(std::string_view record, void* user_data) { static_cast<std::string*>(user_data)->append(record); }
  std::string records_;
};

/// Checks that a package holds no pivot part, no relationship to one and no cache list entry.
void ExpectNoPivotGroup(const std::map<std::string, std::string>& written, std::string_view book_part) {
  for (const auto& [name, body] : written) {
    EXPECT_NE(name.rfind("xl/pivot", 0), 0U) << name;
    EXPECT_FALSE(Contains(body, "relationships/pivotTable\"")) << name;
    EXPECT_FALSE(Contains(body, "relationships/pivotCacheDefinition\"")) << name;
  }
  EXPECT_FALSE(Contains(written.at("[Content_Types].xml"), "/xl/pivot"));
  if (book_part == "xl/workbook.xml") {
    EXPECT_FALSE(Contains(written.at("xl/workbook.xml"), "<pivotCache ")) << written.at("xl/workbook.xml");
  } else {
    const std::string& book = written.at(std::string(book_part));
    EXPECT_TRUE(io::xlsb::read_book_pivot_cache_ids(
                    io::ByteSpan{reinterpret_cast<const std::uint8_t*>(book.data()), book.size()})
                    .empty());
  }
}

/// One edit run on a loaded book: `setup` (no reference moves) then `edit`, each true on success.
struct ReferenceEdit {
  const char* what;
  std::function<bool(Workbook&)> setup;
  std::function<bool(Workbook&)> edit;
};

bool NoSetup(Workbook&) {
  return true;
}

// Sheet 1 ("Sheet1") holds the pivot's source A1:B5 with headers Region / Amt.
bool AddSalesTable(Workbook& wb) {
  TableMetadata table;
  table.sheet_index = 1;
  table.name = "Sales";
  table.display_name = "Sales";
  table.ref = "A1:B5";
  for (const char* column : {"Region", "Amt"}) {
    TableColumn entry;
    entry.name = column;
    table.columns.push_back(std::move(entry));
  }
  return wb.add_table(std::move(table)).has_value();
}

bool AddRateName(Workbook& wb) {
  wb.set_defined_names({DefinedName{"Rate", "Sheet1!$A$1", -1, false, ""}});
  return true;
}

std::vector<ReferenceEdit> XlsxReferenceEdits() {
  return {
      {"rename_sheet", NoSetup, [](Workbook& wb) { return wb.rename_sheet(1, "Data").has_value(); }},
      {"remove_sheet", [](Workbook& wb) { return wb.add_sheet("Extra") == 2U; },
       [](Workbook& wb) { return wb.remove_sheet(2).has_value(); }},
      {"move_sheet", NoSetup, [](Workbook& wb) { return wb.move_sheet(1, 0).has_value(); }},
      {"copy_sheet", NoSetup, [](Workbook& wb) { return wb.copy_sheet(1, 2, std::string("Copy")).has_value(); }},
      {"insert_rows", NoSetup, [](Workbook& wb) { return wb.insert_rows(1, 0, 1).has_value(); }},
      {"delete_rows", NoSetup, [](Workbook& wb) { return wb.delete_rows(1, 9, 1).has_value(); }},
      {"insert_cols", NoSetup, [](Workbook& wb) { return wb.insert_cols(1, 3, 1).has_value(); }},
      {"delete_cols", NoSetup, [](Workbook& wb) { return wb.delete_cols(1, 5, 1).has_value(); }},
      {"insert_cells", NoSetup,
       [](Workbook& wb) { return wb.insert_cells(1, MergeRange{10, 0, 10, 0}, CellShift::kDown).has_value(); }},
      {"delete_cells", NoSetup,
       [](Workbook& wb) { return wb.delete_cells(1, MergeRange{10, 0, 10, 0}, CellShift::kUp).has_value(); }},
      {"move_cells",
       [](Workbook& wb) {
         // The fixture's retained <phoneticPr> refuses a range move; it plays no part in the pivot group.
         wb.sheet(1).mutable_raw_extensions() = WorksheetRawExtensions{};
         return wb.set_cell_value(1, 40, 10, Value::number(7)).has_value();
       },
       [](Workbook& wb) {
         auto moved = wb.move_cells(1, MergeRange{40, 10, 40, 10}, 42, 10);
         EXPECT_TRUE(static_cast<bool>(moved)) << (moved ? std::string() : moved.error().message());
         return moved.has_value();
       }},
      {"resize_table", AddSalesTable,
       [](Workbook& wb) { return wb.resize_table(0, MergeRange{0, 0, 5, 1}).has_value(); }},
      {"rename_table", AddSalesTable,
       [](Workbook& wb) { return wb.rename_table(0, "Revenue", "Revenue").has_value(); }},
      {"rename_table_column", AddSalesTable,
       [](Workbook& wb) { return wb.rename_table_column(0, 1, "Amount").has_value(); }},
      {"insert_table_rows", AddSalesTable, [](Workbook& wb) { return wb.insert_table_rows(1, 0, 1, 1).has_value(); }},
      {"insert_table_columns", AddSalesTable,
       [](Workbook& wb) { return wb.insert_table_columns(1, 0, 2, 2).has_value(); }},
      {"define a name", AddRateName,
       [](Workbook& wb) { return wb.set_defined_name("Fresh", "=Sheet1!$B$2").has_value(); }},
      {"redefine a name", AddRateName,
       [](Workbook& wb) { return wb.set_defined_name("Rate", "=Sheet1!$B$2").has_value(); }},
      {"respell a name", AddRateName,
       [](Workbook& wb) { return wb.set_defined_name("RATE", "=Sheet1!$A$1").has_value(); }},
      {"delete a name", AddRateName, [](Workbook& wb) { return wb.set_defined_name("Rate", "").has_value(); }},
      {"define a sheet-scoped name", NoSetup,
       [](Workbook& wb) { return wb.set_defined_name_scoped("Local", "=Sheet1!$A$1", 1).has_value(); }},
  };
}

// Every part of an unmodelled group, and the relationships part of each, is tagged as such on load.
TEST(PivotSaveItems, UnmodelledPivotGroupPartsAreTaggedOnLoad) {
  const Workbook xlsx = ReadXlsxEntries(UnmodelledGroupSource());
  EXPECT_EQ(xlsx.reference_epoch(), 0U);
  for (const char* path : kGroupParts) {
    const PassthroughPart* part = FindPassthrough(xlsx, path);
    ASSERT_NE(part, nullptr) << path;
    EXPECT_EQ(part->retained_origin, PassthroughPart::RetainedOrigin::kUnmodelledPivot) << path;
    EXPECT_TRUE(part->is_unmodelled()) << path;
  }
  const Workbook xlsb = ReadXlsbEntries(UnmodelledXlsbGroupSource());
  EXPECT_TRUE(xlsb.pivot_caches().empty());
  EXPECT_EQ(xlsb.reference_epoch(), 0U);
  for (const char* path : kXlsbGroupParts) {
    const PassthroughPart* part = FindPassthrough(xlsb, path);
    ASSERT_NE(part, nullptr) << path;
    EXPECT_EQ(part->retained_origin, PassthroughPart::RetainedOrigin::kUnmodelledPivot) << path;
    EXPECT_TRUE(part->is_unmodelled()) << path;
  }
}

// After an edit that moves or respells references, a save leaves the verbatim group out whole, counted as deferred,
// and the saved book is well formed and loads.
TEST(PivotSaveItems, StaleUnmodelledPivotGroupIsLeftOutAfterEachReferenceEdit) {
  const std::map<std::string, std::string> source = UnmodelledGroupSource();
  for (const ReferenceEdit& c : XlsxReferenceEdits()) {
    SCOPED_TRACE(c.what);
    Workbook wb = ReadXlsxEntries(source);
    ASSERT_TRUE(c.setup(wb));
    ASSERT_EQ(wb.reference_epoch(), 0U);
    auto xlsx_baseline = io::write_ooxml_with_result(wb);
    ASSERT_TRUE(static_cast<bool>(xlsx_baseline)) << xlsx_baseline.error().message();
    ExpectSourceGroupKept(source, Entries(xlsx_baseline.value().bytes));
    auto xlsb_baseline = io::xlsb::write_xlsb_with_result(wb);
    ASSERT_TRUE(static_cast<bool>(xlsb_baseline)) << xlsb_baseline.error().message();

    ASSERT_TRUE(c.edit(wb));
    EXPECT_NE(wb.reference_epoch(), 0U);

    LogCapture log;
    auto xlsx = io::write_ooxml_with_result(wb);
    ASSERT_TRUE(static_cast<bool>(xlsx)) << xlsx.error().message();
    EXPECT_TRUE(Contains(log.records(), "pivot.skipped")) << log.records();
    EXPECT_TRUE(Contains(log.records(), "dropped at save after a reference edit")) << log.records();
    EXPECT_EQ(xlsx.value().diagnostics.deferred_feature_count,
              xlsx_baseline.value().diagnostics.deferred_feature_count + 1U);
    ExpectNoPivotGroup(Entries(xlsx.value().bytes), "xl/workbook.xml");
    const std::vector<std::string> xlsx_findings = test::ValidateXlsxPackage(SpanOf(xlsx.value().bytes));
    EXPECT_TRUE(xlsx_findings.empty()) << xlsx_findings.front();
    auto reread = io::read_ooxml(SpanOf(xlsx.value().bytes));
    ASSERT_TRUE(static_cast<bool>(reread)) << reread.error().message();
    EXPECT_TRUE(reread.value().workbook.unmodelled_pivot_caches().empty());

    // An .xlsb save already leaves the .xlsx group out; the edit does not count it twice.
    auto xlsb = io::xlsb::write_xlsb_with_result(wb);
    ASSERT_TRUE(static_cast<bool>(xlsb)) << xlsb.error().message();
    EXPECT_EQ(xlsb.value().diagnostics.deferred_feature_count,
              xlsb_baseline.value().diagnostics.deferred_feature_count);
    ExpectNoPivotGroup(Entries(xlsb.value().bytes), "xl/workbook.bin");
    const std::vector<std::string> xlsb_findings = test::ValidateXlsbPackage(SpanOf(xlsb.value().bytes));
    EXPECT_TRUE(xlsb_findings.empty()) << xlsb_findings.front();
    auto reread_xlsb = io::xlsb::read_xlsb(SpanOf(xlsb.value().bytes));
    ASSERT_TRUE(static_cast<bool>(reread_xlsb)) << reread_xlsb.error().message();
  }
}

// Placing, moving or removing a modelled pivot also makes the unmodelled group stale; the modelled group is kept.
TEST(PivotSaveItems, StaleUnmodelledPivotGroupIsLeftOutAfterAPivotEdit) {
  std::map<std::string, std::string> entries = Entries(ReadFileBytes(ExcelFixture("pivot_blank_item.xlsx")));
  ASSERT_TRUE(AddSecondPivotGroup(entries));
  ASSERT_TRUE(ReplaceIn(entries, kTablePart, "<location ", "<location<"));
  const std::vector<ReferenceEdit> edits = {
      {"add_pivot", NoSetup,
       [](Workbook& wb) {
         std::unique_ptr<pivot::PivotTable> table = wb.sheet(0).pivot_tables().front()->clone();
         table->set_name("PivotAdded");
         table->set_anchor(20, 0, table->span_rows(), table->span_cols());
         return wb.add_pivot(0, std::move(table)).has_value();
       }},
      {"move_pivot", NoSetup, [](Workbook& wb) { return wb.move_pivot(0, 0, 20, 3).has_value(); }},
      {"remove_pivot", NoSetup, [](Workbook& wb) { return wb.remove_pivot(0, 0).has_value(); }},
  };
  for (const ReferenceEdit& c : edits) {
    SCOPED_TRACE(c.what);
    Workbook wb = ReadXlsxEntries(entries);
    ASSERT_EQ(wb.pivot_caches().size(), 1U);
    ASSERT_EQ(wb.sheet(0).pivot_tables().size(), 1U);
    // The same edit on the book without the unmodelled group: whatever the modelled pivot's edit counts is the same.
    Workbook twin = ReadXlsxEntries(Entries(ReadFileBytes(ExcelFixture("pivot_blank_item.xlsx"))));
    ASSERT_EQ(twin.sheet(0).pivot_tables().size(), 1U);
    ASSERT_TRUE(c.edit(twin));
    auto baseline = io::write_ooxml_with_result(twin);
    ASSERT_TRUE(static_cast<bool>(baseline)) << baseline.error().message();

    ASSERT_TRUE(c.edit(wb));
    EXPECT_NE(wb.reference_epoch(), 0U);
    auto saved = io::write_ooxml_with_result(wb);
    ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
    EXPECT_EQ(saved.value().diagnostics.deferred_feature_count,
              baseline.value().diagnostics.deferred_feature_count + 1U);
    const std::map<std::string, std::string> written = Entries(saved.value().bytes);
    std::size_t tables = 0;
    std::size_t definitions = 0;
    for (const auto& [name, body] : written) {
      EXPECT_FALSE(Contains(body, "<location<")) << name;
      tables += name.rfind("xl/pivotTables/pivotTable", 0) == 0 ? 1U : 0U;
      definitions += name.rfind("xl/pivotCache/pivotCacheDefinition", 0) == 0 ? 1U : 0U;
    }
    // The modelled group is written as the twin writes it; a cache no table draws from any more is not written.
    std::size_t twin_tables = 0;
    std::size_t twin_definitions = 0;
    for (const auto& [name, body] : Entries(baseline.value().bytes)) {
      twin_tables += name.rfind("xl/pivotTables/pivotTable", 0) == 0 ? 1U : 0U;
      twin_definitions += name.rfind("xl/pivotCache/pivotCacheDefinition", 0) == 0 ? 1U : 0U;
    }
    EXPECT_EQ(tables, twin_tables);
    EXPECT_EQ(definitions, twin_definitions);
    EXPECT_FALSE(Contains(written.at("xl/workbook.xml"), "cacheId=\"12\"")) << written.at("xl/workbook.xml");
    const std::vector<std::string> findings = test::ValidateXlsxPackage(SpanOf(saved.value().bytes));
    EXPECT_TRUE(findings.empty()) << findings.front();
    auto reread = io::read_ooxml(SpanOf(saved.value().bytes));
    ASSERT_TRUE(static_cast<bool>(reread)) << reread.error().message();
    EXPECT_EQ(reread.value().workbook.sheet(0).pivot_tables().size(), wb.sheet(0).pivot_tables().size());
    EXPECT_TRUE(reread.value().workbook.unmodelled_pivot_caches().empty());
  }
}

// An .xlsb book's unmodelled group is left out of an .xlsb save after a reference edit, with its PIVOTCACHEIDS entry.
TEST(PivotSaveItems, StaleUnmodelledXlsbPivotGroupIsLeftOutAfterAReferenceEdit) {
  const std::map<std::string, std::string> source = UnmodelledXlsbGroupSource();
  const std::vector<ReferenceEdit> edits = {
      {"rename_sheet", NoSetup, [](Workbook& wb) { return wb.rename_sheet(1, "Renamed").has_value(); }},
      {"move_sheet", NoSetup, [](Workbook& wb) { return wb.move_sheet(0, 1).has_value(); }},
      {"remove_sheet", [](Workbook& wb) { return wb.add_sheet("Extra") == 2U; },
       [](Workbook& wb) { return wb.remove_sheet(2).has_value(); }},
      {"insert_rows", NoSetup, [](Workbook& wb) { return wb.insert_rows(1, 40, 1).has_value(); }},
      {"delete_cols", NoSetup, [](Workbook& wb) { return wb.delete_cols(1, 20, 1).has_value(); }},
      {"define a name", NoSetup, [](Workbook& wb) { return wb.set_defined_name("Rate", "=1").has_value(); }},
  };
  for (const ReferenceEdit& c : edits) {
    SCOPED_TRACE(c.what);
    Workbook wb = ReadXlsbEntries(source);
    ASSERT_TRUE(wb.pivot_caches().empty());
    ASSERT_TRUE(c.setup(wb));
    auto xlsb_baseline = io::xlsb::write_xlsb_with_result(wb);
    ASSERT_TRUE(static_cast<bool>(xlsb_baseline)) << xlsb_baseline.error().message();
    auto xlsx_baseline = io::write_ooxml_with_result(wb);
    ASSERT_TRUE(static_cast<bool>(xlsx_baseline)) << xlsx_baseline.error().message();

    ASSERT_TRUE(c.edit(wb));
    EXPECT_NE(wb.reference_epoch(), 0U);
    auto xlsb = io::xlsb::write_xlsb_with_result(wb);
    ASSERT_TRUE(static_cast<bool>(xlsb)) << xlsb.error().message();
    EXPECT_EQ(xlsb.value().diagnostics.deferred_feature_count,
              xlsb_baseline.value().diagnostics.deferred_feature_count + 1U);
    ExpectNoPivotGroup(Entries(xlsb.value().bytes), "xl/workbook.bin");
    const std::vector<std::string> findings = test::ValidateXlsbPackage(SpanOf(xlsb.value().bytes));
    EXPECT_TRUE(findings.empty()) << findings.front();
    auto reread = io::xlsb::read_xlsb(SpanOf(xlsb.value().bytes));
    ASSERT_TRUE(static_cast<bool>(reread)) << reread.error().message();

    // An .xlsx save already leaves the binary group out; the edit does not count it twice.
    auto xlsx = io::write_ooxml_with_result(wb);
    ASSERT_TRUE(static_cast<bool>(xlsx)) << xlsx.error().message();
    EXPECT_EQ(xlsx.value().diagnostics.deferred_feature_count,
              xlsx_baseline.value().diagnostics.deferred_feature_count);
    ExpectNoPivotGroup(Entries(xlsx.value().bytes), "xl/workbook.xml");
  }
}

/// The names of the pivot parts in a saved package, in order.
std::vector<std::string> PivotPartNames(const std::map<std::string, std::string>& entries) {
  std::vector<std::string> names;
  for (const auto& [name, body] : entries) {
    if (name.rfind("xl/pivot", 0) == 0) {
      names.push_back(name);
    }
  }
  return names;
}

// A stale verbatim group the save leaves out holds no part number: the modelled group takes the numbers a book
// without the stale group gives it.
TEST(PivotSaveItems, AStaleUnmodelledGroupLeavesItsPartNumbersToTheGeneratedGroup) {
  std::map<std::string, std::string> entries = Entries(ReadFileBytes(ExcelFixture("pivot_blank_item.xlsx")));
  ASSERT_TRUE(AddSecondPivotGroup(entries));
  ASSERT_TRUE(ReplaceIn(entries, kTablePart, "<location ", "<location<"));
  Workbook wb = ReadXlsxEntries(entries);
  ASSERT_EQ(wb.sheet(0).pivot_tables().size(), 1U);
  Workbook twin = ReadXlsxEntries(Entries(ReadFileBytes(ExcelFixture("pivot_blank_item.xlsx"))));
  ASSERT_TRUE(wb.move_pivot(0, 0, 20, 3).has_value());
  ASSERT_TRUE(twin.move_pivot(0, 0, 20, 3).has_value());

  auto saved = io::write_ooxml_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  auto baseline = io::write_ooxml_with_result(twin);
  ASSERT_TRUE(static_cast<bool>(baseline)) << baseline.error().message();
  const std::vector<std::string> names = PivotPartNames(Entries(saved.value().bytes));
  EXPECT_EQ(names, PivotPartNames(Entries(baseline.value().bytes)));
  EXPECT_EQ(std::count(names.begin(), names.end(), std::string("xl/pivotTables/pivotTable1.xml")), 1);
  const std::vector<std::string> findings = test::ValidateXlsxPackage(SpanOf(saved.value().bytes));
  EXPECT_TRUE(findings.empty()) << findings.front();
}

// The same for an .xlsb save: parts standing as an unmodelled group at the modelled group's own numbers are left
// out once stale, and the regenerated group takes those numbers.
TEST(PivotSaveItems, AStaleUnmodelledXlsbGroupLeavesItsPartNumbersToTheGeneratedGroup) {
  const std::map<std::string, std::string> source = Entries(ReadFileBytes(ExcelFixture(kXlsbPivotFixture)));
  Workbook wb = ReadXlsbEntries(source);
  Workbook twin = ReadXlsbEntries(source);
  ASSERT_EQ(wb.pivot_caches().size(), 1U);
  std::vector<PassthroughPart> parts = wb.passthrough_parts();
  std::size_t retagged = 0;
  for (PassthroughPart& part : parts) {
    if (part.retained_origin == PassthroughPart::RetainedOrigin::kPivotTable ||
        part.retained_origin == PassthroughPart::RetainedOrigin::kPivotCacheDefinition ||
        part.retained_origin == PassthroughPart::RetainedOrigin::kPivotCacheRecords) {
      part.retained_origin = PassthroughPart::RetainedOrigin::kUnmodelledPivot;
      part.model_fingerprint.reset();
      ++retagged;
    }
  }
  ASSERT_GT(retagged, 0U);
  wb.set_passthrough_parts(std::move(parts));
  std::size_t sheet = 0;
  while (sheet < wb.sheet_count() && wb.sheet(sheet).pivot_tables().empty()) {
    ++sheet;
  }
  ASSERT_LT(sheet, wb.sheet_count());
  ASSERT_TRUE(wb.move_pivot(sheet, 0, 60, 12).has_value());
  ASSERT_TRUE(twin.move_pivot(sheet, 0, 60, 12).has_value());

  auto saved = io::xlsb::write_xlsb_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  auto baseline = io::xlsb::write_xlsb_with_result(twin);
  ASSERT_TRUE(static_cast<bool>(baseline)) << baseline.error().message();
  const std::vector<std::string> names = PivotPartNames(Entries(saved.value().bytes));
  EXPECT_EQ(names, PivotPartNames(Entries(baseline.value().bytes)));
  EXPECT_EQ(std::count(names.begin(), names.end(), std::string("xl/pivotTables/pivotTable1.bin")), 1);
  const std::vector<std::string> findings = test::ValidateXlsbPackage(SpanOf(saved.value().bytes));
  EXPECT_TRUE(findings.empty()) << findings.front();
}

// Cell, style and formula edits, recalculation, copy_cells and a save-load round trip move no reference: the group
// stays tagged and is written as read.
TEST(PivotSaveItems, UnmodelledPivotGroupIsKeptVerbatimAcrossNonReferenceEdits) {
  const std::map<std::string, std::string> source = UnmodelledGroupSource();
  Workbook wb = ReadXlsxEntries(source);
  ASSERT_TRUE(wb.set_cell_value(1, 1, 1, Value::number(999)).has_value());
  ASSERT_TRUE(wb.set_cell_xf_index(1, 1, 1, 0).has_value());
  ASSERT_TRUE(wb.set_cell_formula(0, 20, 0, "=SUM(Sheet1!B2:B5)").has_value());
  ASSERT_TRUE(wb.recalc(eval::default_registry()).has_value());
  // The fixture's retained <phoneticPr> refuses a range move or copy; it plays no part in the pivot group.
  wb.sheet(1).mutable_raw_extensions() = WorksheetRawExtensions{};
  ASSERT_TRUE(wb.set_cell_value(1, 40, 10, Value::number(7)).has_value());
  auto copied = wb.copy_cells(1, MergeRange{40, 10, 40, 10}, 42, 10);
  ASSERT_TRUE(static_cast<bool>(copied)) << copied.error().message();
  EXPECT_EQ(wb.reference_epoch(), 0U);

  auto saved = io::write_ooxml_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  ExpectSourceGroupKept(source, Entries(saved.value().bytes));

  auto reread = io::read_ooxml(SpanOf(saved.value().bytes));
  ASSERT_TRUE(static_cast<bool>(reread)) << reread.error().message();
  const Workbook& again = reread.value().workbook;
  EXPECT_EQ(again.reference_epoch(), 0U);
  for (const char* path : kGroupParts) {
    const PassthroughPart* part = FindPassthrough(again, path);
    ASSERT_NE(part, nullptr) << path;
    EXPECT_EQ(part->retained_origin, PassthroughPart::RetainedOrigin::kUnmodelledPivot) << path;
  }
  auto resaved = io::write_ooxml_with_result(again);
  ASSERT_TRUE(static_cast<bool>(resaved)) << resaved.error().message();
  ExpectSourceGroupKept(source, Entries(resaved.value().bytes));
}

// The same for an .xlsb book: its group parts and PIVOTCACHEIDS entry are written as read.
TEST(PivotSaveItems, UnmodelledXlsbPivotGroupIsKeptVerbatimAcrossNonReferenceEdits) {
  const std::map<std::string, std::string> source = UnmodelledXlsbGroupSource();
  Workbook wb = ReadXlsbEntries(source);
  EXPECT_EQ(wb.kept_pivot_cache_ids().size(), 1U);
  ASSERT_TRUE(wb.set_cell_value(1, 30, 10, Value::number(999)).has_value());
  ASSERT_TRUE(wb.set_cell_xf_index(1, 30, 10, 0).has_value());
  ASSERT_TRUE(wb.recalc(eval::default_registry()).has_value());
  EXPECT_EQ(wb.reference_epoch(), 0U);
  auto saved = io::xlsb::write_xlsb_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  const std::map<std::string, std::string> written = Entries(saved.value().bytes);
  for (const char* path : kXlsbGroupParts) {
    const auto it = written.find(path);
    ASSERT_NE(it, written.end()) << path;
    EXPECT_EQ(it->second, source.at(path)) << path;
  }
  const std::string& book = written.at("xl/workbook.bin");
  EXPECT_FALSE(
      io::xlsb::read_book_pivot_cache_ids(io::ByteSpan{reinterpret_cast<const std::uint8_t*>(book.data()), book.size()})
          .empty());
  EXPECT_TRUE(Contains(written.at("xl/_rels/workbook.bin.rels"), "relationships/pivotCacheDefinition\""));
}

// A refused edit, and one that changes nothing, leaves the group current.
TEST(PivotSaveItems, RefusedOrNoOpReferenceEditKeepsTheUnmodelledPivotGroup) {
  const std::map<std::string, std::string> source = UnmodelledGroupSource();
  struct Attempt {
    const char* what;
    bool succeeds;
    std::function<bool(Workbook&)> edit;
  };
  const std::vector<Attempt> attempts = {
      {"rename to a taken name", false, [](Workbook& wb) { return wb.rename_sheet(0, "Sheet1").has_value(); }},
      {"remove a missing sheet", false, [](Workbook& wb) { return wb.remove_sheet(5).has_value(); }},
      {"delete cells shifting down", false,
       [](Workbook& wb) { return wb.delete_cells(1, MergeRange{10, 0, 10, 0}, CellShift::kDown).has_value(); }},
      {"define an invalid name", false, [](Workbook& wb) { return wb.set_defined_name("1bad", "=1").has_value(); }},
      {"rename a missing table", false, [](Workbook& wb) { return wb.rename_table(5, "X", "X").has_value(); }},
      {"remove a missing pivot", false, [](Workbook& wb) { return wb.remove_pivot(0, 0).has_value(); }},
      {"move a sheet onto itself", true, [](Workbook& wb) { return wb.move_sheet(0, 0).has_value(); }},
      {"rename a sheet to its name", true, [](Workbook& wb) { return wb.rename_sheet(1, "Sheet1").has_value(); }},
      {"remove an absent name", true, [](Workbook& wb) { return wb.set_defined_name("Absent", "").has_value(); }},
      {"redefine a name as it is", true,
       [](Workbook& wb) { return AddRateName(wb) && wb.set_defined_name("Rate", "=Sheet1!$A$1").has_value(); }},
      {"rename a table to its name", true,
       [](Workbook& wb) { return AddSalesTable(wb) && wb.rename_table(0, "Sales", "Sales").has_value(); }},
      {"rename a table column to its name", true,
       [](Workbook& wb) { return AddSalesTable(wb) && wb.rename_table_column(0, 0, "Region").has_value(); }},
  };
  for (const Attempt& c : attempts) {
    SCOPED_TRACE(c.what);
    Workbook wb = ReadXlsxEntries(source);
    EXPECT_EQ(c.edit(wb), c.succeeds);
    EXPECT_EQ(wb.reference_epoch(), 0U);
    auto saved = io::write_ooxml_with_result(wb);
    ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
    ExpectSourceGroupKept(source, Entries(saved.value().bytes));
  }
}

// Moving a modelled pivot to the anchor it already has moves nothing, so the unmodelled group beside it is kept.
TEST(PivotSaveItems, PivotMoveOntoItsOwnAnchorKeepsTheUnmodelledPivotGroup) {
  std::map<std::string, std::string> entries = Entries(ReadFileBytes(ExcelFixture("pivot_blank_item.xlsx")));
  ASSERT_TRUE(AddSecondPivotGroup(entries));
  ASSERT_TRUE(ReplaceIn(entries, kTablePart, "<location ", "<location<"));
  Workbook wb = ReadXlsxEntries(entries);
  ASSERT_EQ(wb.sheet(0).pivot_tables().size(), 1U);
  const std::uint32_t row = wb.sheet(0).pivot_tables().front()->anchor_row();
  const std::uint32_t col = wb.sheet(0).pivot_tables().front()->anchor_col();
  ASSERT_TRUE(wb.move_pivot(0, 0, row, col).has_value());
  EXPECT_EQ(wb.reference_epoch(), 0U);
  auto saved = io::write_ooxml_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  const std::map<std::string, std::string> written = Entries(saved.value().bytes);
  bool kept = false;
  for (const auto& [name, body] : written) {
    kept = kept || Contains(body, "<location<");
  }
  EXPECT_TRUE(kept);
  EXPECT_TRUE(Contains(written.at("xl/workbook.xml"), "cacheId=\"12\"")) << written.at("xl/workbook.xml");
}

}  // namespace
}  // namespace formulon
