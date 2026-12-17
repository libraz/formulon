//
// Pivot cache records whose `<x v>` index is spelled off the canonical decimal,
// does not read as an index, or reads past the field's shared items, as Excel
// saved them. The last record (East, Amt 70, Qty 6) carries the spelling; the
// pivot (Region > Product rows, Sum of Amt and Sum of Qty) sits on Sheet2.

#include <cstddef>
#include <cstdint>
#include <cstdio>
#include <memory>
#include <optional>
#include <string>
#include <utility>
#include <vector>

#include "eval/function_registry.h"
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
  EXPECT_TRUE(static_cast<bool>(loaded)) << (loaded ? "" : loaded.error().message);
  return std::move(loaded.value().workbook);
}

Workbook LoadXlsb(const std::vector<std::uint8_t>& bytes) {
  auto loaded = io::xlsb::read_xlsb(io::ByteSpan{bytes.data(), bytes.size()});
  EXPECT_TRUE(static_cast<bool>(loaded)) << (loaded ? "" : loaded.error().message);
  return std::move(loaded.value().workbook);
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
  ASSERT_TRUE(static_cast<bool>(refreshed)) << (refreshed ? "" : refreshed.error().message);
}

TEST(PivotCacheIndexFixture, UnreadableIndexLoadsAndResavesVerbatim) {
  const std::vector<std::uint8_t> bytes = ReadFixture("unreadable_index.xlsx");
  Workbook wb = LoadXlsx(bytes);
  const pivot::PivotCacheRecord& record = Cache(wb).records().at(kLastRecord);
  EXPECT_TRUE(record.cells[kRegion].is_blank());
  EXPECT_TRUE(pivot::record_has_unreadable_index(record));
  EXPECT_FALSE(pivot::cache_has_dangling_index(Cache(wb)));

  auto saved = io::write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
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
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
  const std::string part = Entry(saved.value(), "xl/pivotCache/pivotCacheRecords1.xml");
  EXPECT_EQ(RecordXml(part, kLastRecord), R"(<r><x v="02"/><x v="0"/><n v="70"/><n v="6"/></r>)");
}

TEST(PivotCacheIndexFixture, UnreadableRecordIsLeftOutOfEvaluation) {
  Workbook wb = LoadXlsx(ReadFixture("unreadable_index.xlsx"));
  const std::size_t sheet = PivotSheet(wb);
  pivot::PivotTable& table = *wb.sheet(sheet).mutable_pivot_tables().front();
  // Excel's own re-layout: Sum of Qty switched to Count.
  table.mutable_data_fields().at(1).aggregation = pivot::Aggregation::Count;
  ASSERT_TRUE(static_cast<bool>(wb.project_pivot(sheet, 0U, ReportPlacement::kBlock)));
  const auto [amt, qty] = GrandTotals(wb);
  ASSERT_TRUE(amt.is_number());
  ASSERT_TRUE(qty.is_number());
  EXPECT_EQ(amt.as_number(), 560.0);
  EXPECT_EQ(qty.as_number(), 4.0);
}

TEST(PivotCacheIndexFixture, DanglingIndexLoadsAndResavesVerbatimXlsx) {
  Workbook wb = LoadXlsx(ReadFixture("dangling_index.xlsx"));
  const pivot::PivotCacheRecord& record = Cache(wb).records().at(kLastRecord);
  ASSERT_TRUE(record.cells[kRegion].is_number());
  EXPECT_EQ(record.cells[kRegion].as_number(), 3.0);
  EXPECT_TRUE(pivot::cache_has_dangling_index(Cache(wb)));

  auto saved = io::write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
  const std::string part = Entry(saved.value(), "xl/pivotCache/pivotCacheRecords1.xml");
  EXPECT_EQ(RecordXml(part, kLastRecord), R"(<r><x v="3"/><x v="0"/><n v="70"/><n v="6"/></r>)");
}

TEST(PivotCacheIndexFixture, DanglingIndexKeepsTheReportAsSaved) {
  Workbook wb = LoadXlsx(ReadFixture("dangling_index.xlsx"));
  ASSERT_TRUE(static_cast<bool>(wb.project_pivot(PivotSheet(wb), 0U, ReportPlacement::kBlock)));
  const auto [amt, qty] = GrandTotals(wb);
  ASSERT_TRUE(amt.is_number());
  ASSERT_TRUE(qty.is_number());
  EXPECT_EQ(amt.as_number(), 630.0);
  EXPECT_EQ(qty.as_number(), 20.0);
}

TEST(PivotCacheIndexFixture, DanglingIndexLoadsAndResavesVerbatimXlsb) {
  Workbook wb = LoadXlsb(ReadFixture("dangling_index.xlsb"));
  EXPECT_TRUE(pivot::cache_has_dangling_index(Cache(wb)));

  auto saved = io::xlsb::write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
  // BrtPCRRecord (0x21 0x18): Region index u32 3, Product index 0, Amt 70.0, Qty 6.0.
  std::string record("\x21\x18\x03\x00\x00\x00\x00\x00\x00\x00", 10);
  record += std::string("\x00\x00\x00\x00\x00\x80\x51\x40\x00\x00\x00\x00\x00\x00\x18\x40", 16);
  const std::string part = Entry(saved.value(), "xl/pivotCache/pivotCacheRecords1.bin");
  EXPECT_NE(part.find(record), std::string::npos);
}

TEST(PivotCacheIndexFixture, DanglingIndexRefusesAGroupingEdit) {
  Workbook wb = LoadXlsx(ReadFixture("dangling_index.xlsx"));
  const auto refused = wb.check_numeric_group(PivotSheet(wb), 0U, kAmt, std::nullopt, std::nullopt, 100.0);
  ASSERT_FALSE(static_cast<bool>(refused));
  EXPECT_EQ(refused.error().code, FormulonErrorCode::kPreconditionFailed);

  Workbook control = LoadXlsx(ReadFixture("leading_zero_index.xlsx"));
  EXPECT_TRUE(
      static_cast<bool>(control.check_numeric_group(PivotSheet(control), 0U, kAmt, std::nullopt, std::nullopt, 100.0)));
}

TEST(PivotCacheIndexFixture, DanglingIndexRefusesANewPivot) {
  Workbook wb = LoadXlsx(ReadFixture("dangling_index.xlsx"));
  auto table = std::make_unique<pivot::PivotTable>();
  table->set_name("PivotTable2");
  table->set_pivot_cache_id(Cache(wb).cache_id());
  const std::size_t sheet = PivotSheet(wb);
  const auto refused = wb.add_pivot(sheet, std::move(table));
  ASSERT_FALSE(static_cast<bool>(refused));
  EXPECT_EQ(refused.error().code, FormulonErrorCode::kPreconditionFailed);
  EXPECT_EQ(wb.sheet(sheet).pivot_tables().size(), 1U);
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

}  // namespace
}  // namespace formulon
