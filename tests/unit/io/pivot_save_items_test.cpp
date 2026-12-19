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

}  // namespace
}  // namespace formulon
