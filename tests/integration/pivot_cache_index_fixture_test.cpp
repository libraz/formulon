//
// Pivot cache records whose `<x v>` index is spelled off the canonical decimal,
// does not read as an index, or reads past the field's shared items, and the
// invalid caches Excel saves from them, as Excel saved them. The last record
// (East, Amt 70, Qty 6) carries the spelling; the pivot (Region > Product rows,
// Sum of Amt and Sum of Qty) sits on Sheet2. invalid_short_*.xlsb stop their
// records stream at the unreadable record; invalid_no_records.* are Excel's
// re-saves of one, without records. Behaviour as measured on Mac Excel 16.118.

#include <cstddef>
#include <cstdint>
#include <cstdio>
#include <iterator>
#include <memory>
#include <optional>
#include <string>
#include <utility>
#include <vector>

#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/writer.h"
#include "io/zip_reader.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_table.h"
#include "pivot/record_access.h"
#include "sheet.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon {
namespace {

constexpr std::size_t kLastRecord = 4U;
constexpr std::size_t kRegion = 0U;
constexpr std::size_t kAmt = 2U;

std::vector<std::uint8_t> ReadFixture(const std::string& name) {
  const std::string path = std::string(FORMULON_FIXTURES_DIR) + "/excel/pivot_cache_index/" + name;
  std::vector<std::uint8_t> out;
  FILE* file = std::fopen(path.c_str(), "rb");
  if (file == nullptr) {
    ADD_FAILURE() << "missing fixture " << path;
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

Workbook LoadXlsx(const std::vector<std::uint8_t>& bytes) {
  auto loaded = io::read_ooxml(io::ByteSpan{bytes.data(), bytes.size()});
  EXPECT_TRUE(static_cast<bool>(loaded)) << (loaded ? "" : loaded.error().message());
  return std::move(loaded.value().workbook);
}

Workbook LoadXlsb(const std::vector<std::uint8_t>& bytes) {
  auto loaded = io::xlsb::read_xlsb(io::ByteSpan{bytes.data(), bytes.size()});
  EXPECT_TRUE(static_cast<bool>(loaded)) << (loaded ? "" : loaded.error().message());
  return std::move(loaded.value().workbook);
}

bool HasEntry(const std::vector<std::uint8_t>& package, const std::string& name) {
  io::ZipReader zip;
  EXPECT_TRUE(zip.open(io::ByteSpan{package.data(), package.size()}).has_value());
  return zip.read_entry(name).has_value();
}

std::string Entry(const std::vector<std::uint8_t>& package, const std::string& name) {
  io::ZipReader zip;
  EXPECT_TRUE(zip.open(io::ByteSpan{package.data(), package.size()}).has_value());
  auto bytes = zip.read_entry(name);
  EXPECT_TRUE(bytes.has_value()) << name;
  return bytes ? std::string(bytes.value().begin(), bytes.value().end()) : std::string();
}

// The `index`-th `<r>...</r>` of a records part.
std::string RecordXml(const std::string& part, std::size_t index) {
  std::size_t at = 0;
  for (std::size_t i = 0; i <= index; ++i) {
    at = part.find("<r>", i == 0 ? 0 : at + 1);
    if (at == std::string::npos) {
      return {};
    }
  }
  const std::size_t end = part.find("</r>", at);
  return end == std::string::npos ? std::string() : part.substr(at, end + 4 - at);
}

// The BrtBeginPivotCacheDef (179) payload of an xlsb cache definition part.
std::string DefinitionHeader(const std::string& part) {
  std::size_t at = 0;
  const auto varint = [&part, &at]() {
    std::size_t value = 0;
    for (unsigned shift = 0; at < part.size(); shift += 7U) {
      const auto byte = static_cast<unsigned char>(part[at++]);
      value |= static_cast<std::size_t>(byte & 0x7FU) << shift;
      if ((byte & 0x80U) == 0U) {
        break;
      }
    }
    return value;
  };
  while (at < part.size()) {
    const std::size_t type = varint();
    const std::size_t size = varint();
    if (type == 179U) {
      return part.substr(at, size);
    }
    at += size;
  }
  ADD_FAILURE() << "no BrtBeginPivotCacheDef";
  return {};
}

constexpr std::size_t kDefFlags = 3U;
constexpr std::size_t kDefPresence = 16U;
constexpr char kFlagsInvalid = '\x13';
constexpr char kPresenceByAndRecords = '\x03';
constexpr char kPresenceByOnly = '\x01';

std::size_t PivotSheet(const Workbook& wb) {
  for (std::size_t s = 0; s < wb.sheet_count(); ++s) {
    if (!wb.sheet(s).pivot_tables().empty()) {
      return s;
    }
  }
  ADD_FAILURE() << "no pivot";
  return 0;
}

const pivot::PivotCache& Cache(const Workbook& wb) {
  return *wb.pivot_caches().front();
}

// The two data cells of the report's Grand Total row: "総計" as the ja-JP Excel saved it, "Grand Total" as the
// default profile re-lays it.
std::pair<Value, Value> GrandTotals(const Workbook& wb) {
  const Sheet& sheet = wb.sheet(PivotSheet(wb));
  for (std::uint32_t row = 0; row < 40U; ++row) {
    const Value label = sheet.resolve_cell_value(row, 0U);
    if (label.is_text() && (label.as_text() == "Grand Total" || label.as_text() == "\xE7\xB7\x8F\xE8\xA8\x88")) {
      return {sheet.resolve_cell_value(row, 2U), sheet.resolve_cell_value(row, 3U)};
    }
  }
  ADD_FAILURE() << "no Grand Total row";
  return {Value::blank(), Value::blank()};
}

void Refresh(Workbook& wb) {
  const auto refreshed = wb.refresh_pivot_cache(Cache(wb).cache_id(), eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(refreshed)) << (refreshed ? "" : refreshed.error().message());
}

TEST(PivotCacheIndexFixture, UnreadableIndexLoadsAndResavesVerbatim) {
  const std::vector<std::uint8_t> bytes = ReadFixture("unreadable_index.xlsx");
  Workbook wb = LoadXlsx(bytes);
  const pivot::PivotCacheRecord& record = Cache(wb).records().at(kLastRecord);
  EXPECT_TRUE(record.cells[kRegion].is_blank());
  EXPECT_TRUE(pivot::record_has_unreadable_index(record));
  EXPECT_FALSE(pivot::cache_has_dangling_index(Cache(wb)));

  auto saved = io::write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  const std::string part = Entry(saved.value(), "xl/pivotCache/pivotCacheRecords1.xml");
  EXPECT_EQ(RecordXml(part, kLastRecord), R"(<r><x v="abc"/><x v="0"/><n v="70"/><n v="6"/></r>)");
}

TEST(PivotCacheIndexFixture, LeadingZeroIndexResavesVerbatim) {
  Workbook wb = LoadXlsx(ReadFixture("leading_zero_index.xlsx"));
  const pivot::PivotCacheRecord& record = Cache(wb).records().at(kLastRecord);
  ASSERT_TRUE(record.cells[kRegion].is_number());
  EXPECT_EQ(record.cells[kRegion].as_number(), 2.0);
  EXPECT_FALSE(pivot::record_has_unreadable_index(record));

  auto saved = io::write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  const std::string part = Entry(saved.value(), "xl/pivotCache/pivotCacheRecords1.xml");
  EXPECT_EQ(RecordXml(part, kLastRecord), R"(<r><x v="02"/><x v="0"/><n v="70"/><n v="6"/></r>)");
}

TEST(PivotCacheIndexFixture, DanglingIndexLoadsAndResavesVerbatimXlsx) {
  Workbook wb = LoadXlsx(ReadFixture("dangling_index.xlsx"));
  const pivot::PivotCacheRecord& record = Cache(wb).records().at(kLastRecord);
  ASSERT_TRUE(record.cells[kRegion].is_number());
  EXPECT_EQ(record.cells[kRegion].as_number(), 3.0);
  EXPECT_TRUE(pivot::cache_has_dangling_index(Cache(wb)));

  auto saved = io::write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  const std::string part = Entry(saved.value(), "xl/pivotCache/pivotCacheRecords1.xml");
  EXPECT_EQ(RecordXml(part, kLastRecord), R"(<r><x v="3"/><x v="0"/><n v="70"/><n v="6"/></r>)");
}

TEST(PivotCacheIndexFixture, DanglingIndexLoadsAndResavesVerbatimXlsb) {
  Workbook wb = LoadXlsb(ReadFixture("dangling_index.xlsb"));
  EXPECT_TRUE(pivot::cache_has_dangling_index(Cache(wb)));

  auto saved = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  // BrtPCRRecord (0x21 0x18): Region index u32 3, Product index 0, Amt 70.0, Qty 6.0.
  std::string record("\x21\x18\x03\x00\x00\x00\x00\x00\x00\x00", 10);
  record += std::string("\x00\x00\x00\x00\x00\x80\x51\x40\x00\x00\x00\x00\x00\x00\x18\x40", 16);
  const std::string part = Entry(saved.value(), "xl/pivotCache/pivotCacheRecords1.bin");
  EXPECT_NE(part.find(record), std::string::npos);
}

// Both index classes leave every report on the cache as drawn until a refresh (Mac Excel 16.118): a re-layout,
// a grouping edit, a new report and Show Details are refused.
const char* const kRefusedIndexFixtures[] = {"unreadable_index.xlsx", "dangling_index.xlsx"};

// The first data cell of the report (C4: East / A, Amt 70).
constexpr std::uint32_t kDataRow = 3U;
constexpr std::uint32_t kDataCol = 2U;

TEST(PivotCacheIndexFixture, IndexClassesKeepTheReportAsSaved) {
  for (const char* name : kRefusedIndexFixtures) {
    SCOPED_TRACE(name);
    Workbook wb = LoadXlsx(ReadFixture(name));
    EXPECT_TRUE(pivot::cache_refuses_relayout(Cache(wb)));
    const std::size_t sheet = PivotSheet(wb);
    pivot::PivotTable& table = *wb.sheet(sheet).mutable_pivot_tables().front();
    // Excel's own re-layout attempt: Sum of Qty switched to Count.
    table.mutable_data_fields().at(1).aggregation = pivot::Aggregation::Count;
    ASSERT_TRUE(static_cast<bool>(wb.project_pivot(sheet, 0U, ReportPlacement::kBlock)));
    const auto [amt, qty] = GrandTotals(wb);
    ASSERT_TRUE(amt.is_number());
    ASSERT_TRUE(qty.is_number());
    EXPECT_EQ(amt.as_number(), 630.0);
    EXPECT_EQ(qty.as_number(), 20.0);
  }
}

TEST(PivotCacheIndexFixture, IndexClassesRefuseAGroupingEdit) {
  for (const char* name : kRefusedIndexFixtures) {
    SCOPED_TRACE(name);
    Workbook wb = LoadXlsx(ReadFixture(name));
    const auto refused = wb.check_numeric_group(PivotSheet(wb), 0U, kAmt, std::nullopt, std::nullopt, 100.0);
    ASSERT_FALSE(static_cast<bool>(refused));
    EXPECT_EQ(refused.error().code, FormulonErrorCode::kPreconditionFailed);
    EXPECT_EQ(refused.error().message(), pivot::kRelayoutRefusal);
  }
  Workbook control = LoadXlsx(ReadFixture("leading_zero_index.xlsx"));
  EXPECT_TRUE(
      static_cast<bool>(control.check_numeric_group(PivotSheet(control), 0U, kAmt, std::nullopt, std::nullopt, 100.0)));
}

TEST(PivotCacheIndexFixture, IndexClassesRefuseANewPivot) {
  for (const char* name : kRefusedIndexFixtures) {
    SCOPED_TRACE(name);
    Workbook wb = LoadXlsx(ReadFixture(name));
    auto table = std::make_unique<pivot::PivotTable>();
    table->set_name("PivotTable2");
    table->set_pivot_cache_id(Cache(wb).cache_id());
    const std::size_t sheet = PivotSheet(wb);
    const auto refused = wb.add_pivot(sheet, std::move(table));
    ASSERT_FALSE(static_cast<bool>(refused));
    EXPECT_EQ(refused.error().code, FormulonErrorCode::kPreconditionFailed);
    EXPECT_EQ(wb.sheet(sheet).pivot_tables().size(), 1U);
  }
}

TEST(PivotCacheIndexFixture, IndexClassesRefuseShowDetails) {
  for (const char* name : kRefusedIndexFixtures) {
    SCOPED_TRACE(name);
    Workbook wb = LoadXlsx(ReadFixture(name));
    const std::size_t sheets = wb.sheet_count();
    const auto refused = wb.show_pivot_details(PivotSheet(wb), 0U, kDataRow, kDataCol);
    ASSERT_FALSE(static_cast<bool>(refused));
    EXPECT_EQ(refused.error().code, FormulonErrorCode::kPreconditionFailed);
    EXPECT_EQ(refused.error().message(), pivot::kRelayoutRefusal);
    EXPECT_EQ(wb.sheet_count(), sheets);
  }
  Workbook control = LoadXlsx(ReadFixture("leading_zero_index.xlsx"));
  const std::size_t sheets = control.sheet_count();
  const auto shown = control.show_pivot_details(PivotSheet(control), 0U, kDataRow, kDataCol);
  ASSERT_TRUE(static_cast<bool>(shown)) << (shown ? "" : shown.error().message());
  EXPECT_EQ(control.sheet_count(), sheets + 1U);
}

TEST(PivotCacheIndexFixture, RefreshClearsBothClasses) {
  for (const char* name : {"unreadable_index.xlsx", "dangling_index.xlsx"}) {
    SCOPED_TRACE(name);
    Workbook wb = LoadXlsx(ReadFixture(name));
    Refresh(wb);
    const pivot::PivotCache& cache = Cache(wb);
    EXPECT_FALSE(pivot::cache_has_dangling_index(cache));
    for (const pivot::PivotCacheRecord& record : cache.records()) {
      EXPECT_TRUE(record.index_texts.empty());
    }
    const Value region = pivot::cell_value(cache, cache.records().at(kLastRecord), kRegion);
    ASSERT_TRUE(region.is_text());
    EXPECT_EQ(region.as_text(), "East");
  }
}

const char* const kInvalidFixtures[] = {"invalid_short_last.xlsb", "invalid_short_mid.xlsb", "invalid_no_records.xlsb",
                                        "invalid_no_records.xlsx"};

Workbook LoadFixture(const std::string& name) {
  const std::vector<std::uint8_t> bytes = ReadFixture(name);
  return name.size() > 5U && name.compare(name.size() - 5U, 5U, ".xlsb") == 0 ? LoadXlsb(bytes) : LoadXlsx(bytes);
}

TEST(PivotCacheIndexFixture, InvalidCacheKeepsTheReportAsSaved) {
  for (const char* name : kInvalidFixtures) {
    SCOPED_TRACE(name);
    Workbook wb = LoadFixture(name);
    ASSERT_EQ(wb.pivot_caches().size(), 1U);
    const pivot::PivotCache& cache = Cache(wb);
    EXPECT_TRUE(cache.records_invalid());
    EXPECT_TRUE(cache.records().empty());
    EXPECT_EQ(cache.record_count_to_save(), 5U);
    EXPECT_TRUE(pivot::cache_refuses_relayout(cache));
    ASSERT_TRUE(static_cast<bool>(wb.project_pivot(PivotSheet(wb), 0U, ReportPlacement::kBlock)));
    const auto [amt, qty] = GrandTotals(wb);
    ASSERT_TRUE(amt.is_number());
    ASSERT_TRUE(qty.is_number());
    EXPECT_EQ(amt.as_number(), 630.0);
    EXPECT_EQ(qty.as_number(), 20.0);
  }
}

TEST(PivotCacheIndexFixture, InvalidCacheRefusesEveryReLayout) {
  for (const char* name : kInvalidFixtures) {
    SCOPED_TRACE(name);
    Workbook wb = LoadFixture(name);
    ASSERT_EQ(wb.pivot_caches().size(), 1U);
    const std::size_t sheet = PivotSheet(wb);
    const auto grouping = wb.check_numeric_group(sheet, 0U, kAmt, std::nullopt, std::nullopt, 100.0);
    ASSERT_FALSE(static_cast<bool>(grouping));
    EXPECT_EQ(grouping.error().code, FormulonErrorCode::kPreconditionFailed);
    auto table = std::make_unique<pivot::PivotTable>();
    table->set_name("PivotTable2");
    table->set_pivot_cache_id(Cache(wb).cache_id());
    const auto added = wb.add_pivot(sheet, std::move(table));
    ASSERT_FALSE(static_cast<bool>(added));
    EXPECT_EQ(added.error().code, FormulonErrorCode::kPreconditionFailed);
    const auto details = wb.show_pivot_details(sheet, 0U, kDataRow, kDataCol);
    ASSERT_FALSE(static_cast<bool>(details));
    EXPECT_EQ(details.error().code, FormulonErrorCode::kPreconditionFailed);
  }
}

TEST(PivotCacheIndexFixture, InvalidCacheSavesWithoutRecords) {
  for (const char* name : kInvalidFixtures) {
    SCOPED_TRACE(name);
    Workbook wb = LoadFixture(name);
    ASSERT_EQ(wb.pivot_caches().size(), 1U);

    auto xlsx = io::write_ooxml(wb);
    ASSERT_TRUE(static_cast<bool>(xlsx)) << xlsx.error().message();
    EXPECT_FALSE(HasEntry(xlsx.value(), "xl/pivotCache/pivotCacheRecords1.xml"));
    const std::string definition = Entry(xlsx.value(), "xl/pivotCache/pivotCacheDefinition1.xml");
    EXPECT_NE(definition.find(R"( invalid="1")"), std::string::npos);
    EXPECT_NE(definition.find(R"( recordCount="5")"), std::string::npos);
    EXPECT_EQ(definition.find(" r:id="), std::string::npos);

    auto xlsb = io::xlsb::write_xlsb(wb);
    ASSERT_TRUE(static_cast<bool>(xlsb)) << xlsb.error().message();
    EXPECT_FALSE(HasEntry(xlsb.value(), "xl/pivotCache/pivotCacheRecords1.bin"));
    const std::string header = DefinitionHeader(Entry(xlsb.value(), "xl/pivotCache/pivotCacheDefinition1.bin"));
    ASSERT_GT(header.size(), kDefPresence);
    EXPECT_EQ(header[kDefFlags], kFlagsInvalid);
    EXPECT_EQ(header[kDefPresence], kPresenceByOnly);
  }
}

// lastRefreshFeature is a version-stamped text (Autorefresh on every cache Mac Excel 16.118 saves): any text is kept
// through the xlsb records and the xlsx extension alike, and the pivot loads whatever it says.
TEST(PivotCacheIndexFixture, AnyRefreshFeatureTextIsCarriedVerbatim) {
  constexpr const char* kSaved = "<xxpvi:lastRefreshFeature>Autorefresh</xxpvi:lastRefreshFeature>";
  constexpr const char* kFuture = "<xxpvi:lastRefreshFeature>Future &amp; &lt;Next&gt;</xxpvi:lastRefreshFeature>";
  Workbook wb = LoadXlsx(ReadFixture("invalid_no_records.xlsx"));
  ASSERT_EQ(wb.pivot_caches().size(), 1U);
  std::string& ext = wb.mutable_pivot_caches().front()->mutable_trailing_children_after_calculated_xml();
  const std::size_t at = ext.find(kSaved);
  ASSERT_NE(at, std::string::npos) << ext;
  ext.replace(at, std::string(kSaved).size(), kFuture);

  auto xlsb = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(xlsb)) << xlsb.error().message();
  Workbook reread = LoadXlsb(xlsb.value());
  ASSERT_EQ(reread.pivot_caches().size(), 1U);
  ASSERT_EQ(reread.sheet(PivotSheet(reread)).pivot_tables().size(), 1U);
  auto xlsx = io::write_ooxml(reread);
  ASSERT_TRUE(static_cast<bool>(xlsx)) << xlsx.error().message();
  EXPECT_NE(Entry(xlsx.value(), "xl/pivotCache/pivotCacheDefinition1.xml").find(kFuture), std::string::npos);
}

TEST(PivotCacheIndexFixture, UnreadableIndexSavesAsXlsbStreamStoppedThere) {
  Workbook wb = LoadXlsx(ReadFixture("unreadable_index.xlsx"));
  auto saved = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  // Excel's save of the same records: the four before the unreadable one, under a count of five, with no end record.
  const std::vector<std::uint8_t> excel = ReadFixture("invalid_short_last.xlsb");
  EXPECT_EQ(Entry(saved.value(), "xl/pivotCache/pivotCacheRecords1.bin"),
            Entry(excel, "xl/pivotCache/pivotCacheRecords1.bin"));
  const std::string header = DefinitionHeader(Entry(saved.value(), "xl/pivotCache/pivotCacheDefinition1.bin"));
  ASSERT_GT(header.size(), kDefPresence);
  EXPECT_EQ(header[kDefFlags], kFlagsInvalid);
  EXPECT_EQ(header[kDefPresence], kPresenceByAndRecords);
  // The save leaves the loaded cache as it was.
  EXPECT_FALSE(Cache(wb).records_invalid());
  EXPECT_EQ(Cache(wb).records().size(), 5U);

  Workbook reread = LoadXlsb(saved.value());
  EXPECT_TRUE(Cache(reread).records_invalid());
  EXPECT_EQ(Cache(reread).record_count_to_save(), 5U);
}

TEST(PivotCacheIndexFixture, RefreshClearsAnInvalidCache) {
  for (const char* name : kInvalidFixtures) {
    SCOPED_TRACE(name);
    Workbook wb = LoadFixture(name);
    ASSERT_EQ(wb.pivot_caches().size(), 1U);
    Refresh(wb);
    const pivot::PivotCache& cache = Cache(wb);
    EXPECT_FALSE(cache.records_invalid());
    EXPECT_FALSE(pivot::cache_refuses_relayout(cache));
    ASSERT_EQ(cache.records().size(), 5U);
    const Value region = pivot::cell_value(cache, cache.records().at(kLastRecord), kRegion);
    ASSERT_TRUE(region.is_text());
    EXPECT_EQ(region.as_text(), "East");

    auto saved = io::write_ooxml(wb);
    ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
    EXPECT_TRUE(HasEntry(saved.value(), "xl/pivotCache/pivotCacheRecords1.xml"));
    EXPECT_EQ(Entry(saved.value(), "xl/pivotCache/pivotCacheDefinition1.xml").find(" invalid="), std::string::npos);
  }
}

// GETPIVOTDATA reads the report as drawn: the leaves, and the grand totals, the cells show before any refresh.
TEST(PivotCacheIndexFixture, InvalidCacheAnswersGetPivotDataFromTheDrawnReport) {
  const struct {
    const char* formula;
    double drawn;
  } kLookups[] = {
      {"=GETPIVOTDATA(\"Sum of Amt\",$A$3,\"Region\",\"North\",\"Product\",\"B\")", 90.0},
      {"=GETPIVOTDATA(\"Sum of Qty\",$A$3,\"Region\",\"South\",\"Product\",\"A\")", 5.0},
      {"=GETPIVOTDATA(\"Sum of Amt\",$A$3,\"Region\",\"East\",\"Product\",\"A\")", 70.0},
      {"=GETPIVOTDATA(\"Sum of Amt\",$A$3)", 630.0},
      {"=GETPIVOTDATA(\"Sum of Qty\",$A$3)", 20.0},
  };
  for (const char* name : kInvalidFixtures) {
    SCOPED_TRACE(name);
    Workbook wb = LoadFixture(name);
    ASSERT_EQ(wb.pivot_caches().size(), 1U);
    ASSERT_TRUE(Cache(wb).records().empty());
    const std::size_t sheet = PivotSheet(wb);
    for (std::uint32_t i = 0; i < std::size(kLookups); ++i) {
      ASSERT_TRUE(wb.set_cell_formula(sheet, 20U + i, 8U, kLookups[i].formula).has_value());
    }
    ASSERT_TRUE(wb.recalc(eval::default_registry()).has_value());
    for (std::uint32_t i = 0; i < std::size(kLookups); ++i) {
      SCOPED_TRACE(kLookups[i].formula);
      const Value got = wb.sheet(sheet).resolve_cell_value(20U + i, 8U);
      ASSERT_TRUE(got.is_number());
      EXPECT_EQ(got.as_number(), kLookups[i].drawn);
    }
  }
}

}  // namespace
}  // namespace formulon
