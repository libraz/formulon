//
// What an .xlsx save writes for a pivot's `<rowItems>` / `<colItems>` and its
// cache's `refreshOnLoad`: lines generated from the projected report for an
// edited table, the bytes read for an untouched one, and a rebuild on open
// whenever an edited table gets no lines.

#include <cstddef>
#include <cstdint>
#include <cstdio>
#include <map>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "eval/function_registry.h"
#include "excel_profile.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/retained_part_fingerprint.h"
#include "io/xlsb/writer.h"
#include "miniz.h"
#include "passthrough_part.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_table.h"
#include "sheet.h"
#include "utils/error.h"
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
  EXPECT_TRUE(static_cast<bool>(read_or)) << relative << ": " << (read_or ? "" : read_or.error().message);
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
  EXPECT_TRUE(static_cast<bool>(read_or)) << relative << ": " << (read_or ? "" : read_or.error().message);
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
  EXPECT_TRUE(static_cast<bool>(bytes_or)) << (bytes_or ? "" : bytes_or.error().message);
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
  // A field listing its items without data has no measured line encoding.
  table->mutable_fields()[0].show_all = true;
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
  EXPECT_TRUE(static_cast<bool>(saved)) << (saved ? "" : saved.error().message);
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
    ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message;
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
    ASSERT_TRUE(static_cast<bool>(reread)) << reread.error().message;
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
    ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message;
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
  ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message;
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
    {"malformed cache records", kRecordsPart, "<n v=\"100\"/>", "<n v=\"100\">"},
    {"cache records boolean not a boolean", kRecordsPart, "<n v=\"100\"/>", "<b v=\"maybe\"/>"},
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
  ASSERT_TRUE(static_cast<bool>(baseline)) << baseline.error().message;
  for (const PivotCorruption& c : kPivotCorruptions) {
    SCOPED_TRACE(c.what);
    std::map<std::string, std::string> entries = fixture;
    ASSERT_TRUE(ReplaceIn(entries, c.part, c.from, c.to));
    const std::vector<std::uint8_t> package = Pack(entries);
    auto read_or = io::read_ooxml(io::ByteSpan{package.data(), package.size()});
    ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message;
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
    ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message;
    const std::map<std::string, std::string> written = Entries(bytes_or.value());
    ExpectSourceGroupKept(entries, written);

    // The saved book loads again, the group still unmodelled.
    auto again = io::read_ooxml(io::ByteSpan{bytes_or.value().data(), bytes_or.value().size()});
    ASSERT_TRUE(static_cast<bool>(again)) << again.error().message;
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
  ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message;
  Workbook wb = std::move(read_or.value().workbook);
  ASSERT_EQ(wb.pivot_caches().size(), 1U);
  EXPECT_EQ(wb.pivot_caches().front()->cache_id(), 13U);
  ASSERT_EQ(wb.sheet(0).pivot_tables().size(), 1U);
  EXPECT_EQ(wb.sheet(0).pivot_tables().front()->pivot_cache_id(), 13U);

  auto bytes_or = io::write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message;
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
  ASSERT_TRUE(static_cast<bool>(again)) << again.error().message;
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
  ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message;
  auto saved = io::xlsb::write_xlsb_with_result(read_or.value().workbook);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
  EXPECT_GE(saved.value().diagnostics.deferred_feature_count, 2U);
  EXPECT_EQ(saved.value().diagnostics.dropped_relationship_count, 0U);
  for (const auto& [name, body] : Entries(saved.value().bytes)) {
    EXPECT_NE(name.rfind("xl/pivot", 0), 0U) << name;
    EXPECT_FALSE(Contains(body, "pivotTable+xml")) << name;
  }
  auto reread = io::xlsb::read_xlsb(io::ByteSpan{saved.value().bytes.data(), saved.value().bytes.size()});
  ASSERT_TRUE(static_cast<bool>(reread)) << reread.error().message;
}

}  // namespace
}  // namespace formulon
