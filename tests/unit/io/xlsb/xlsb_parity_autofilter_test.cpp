// The sheet AutoFilter block the xlsb codec writes from the model, held against Excel 16.115's own xlsb saves of the
// same sources (tests/fixtures/excel/xlsb_parity/autofilter).

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <cstdio>
#include <string>
#include <utility>
#include <vector>

#include "auto_filter.h"
#include "field_read_message.h"
#include "gtest/gtest.h"
#include "io/auto_filter_xml.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/auto_filter_records.h"
#include "io/xlsb/frt_records.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_ids.h"
#include "io/xlsb/record_writer.h"
#include "io/xlsb/writer.h"
#include "io/zip_reader.h"
#include "sheet.h"
#include "workbook.h"
#include "writer_test_helpers.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon {
namespace io {
namespace xlsb {
namespace {

using Bytes = std::vector<std::uint8_t>;
using Records = std::vector<std::pair<std::uint16_t, Bytes>>;

Bytes ReadFile(const std::string& path) {
  Bytes out;
  FILE* f = std::fopen(path.c_str(), "rb");
  if (f == nullptr) {
    ADD_FAILURE() << "could not open fixture: " << path;
    return out;
  }
  std::fseek(f, 0, SEEK_END);
  const long size = std::ftell(f);
  std::fseek(f, 0, SEEK_SET);
  out.resize(size > 0 ? static_cast<std::size_t>(size) : 0U);
  if (std::fread(out.data(), 1, out.size(), f) != out.size()) {
    ADD_FAILURE() << "short read on fixture: " << path;
  }
  std::fclose(f);
  return out;
}

std::string Fixture(const std::string& name) {
  return std::string(FORMULON_FIXTURES_DIR) + "/excel/xlsb_parity/autofilter/" + name;
}

Records AsRecords(const Bytes& stream) {
  Records out;
  for (const FramedRecord& rec : split_records(stream)) {
    out.emplace_back(rec.type, Bytes(rec.payload.data, rec.payload.data + rec.payload.size));
  }
  return out;
}

/// The first worksheet's records from BrtBeginAFilter through its BrtEndAFilter.
Records ExcelBlock(const std::string& name) {
  const Bytes package = ReadFile(Fixture(name + ".xlsb"));
  ZipReader zip;
  EXPECT_TRUE(static_cast<bool>(zip.open(SpanOf(package))));
  auto part = zip.read_entry("xl/worksheets/sheet1.bin");
  EXPECT_TRUE(static_cast<bool>(part));
  Records out;
  if (!part) {
    return out;
  }
  bool inside = false;
  for (auto& rec : AsRecords(part.value())) {
    inside = inside || rec.first == kBeginAFilter;
    if (inside) {
      out.push_back(std::move(rec));
      if (out.back().first == kBrtEndAFilter) {
        break;
      }
    }
  }
  return out;
}

Bytes PartOf(const Bytes& package, const std::string& path) {
  ZipReader zip;
  EXPECT_TRUE(static_cast<bool>(zip.open(SpanOf(package))));
  auto part = zip.read_entry(path);
  EXPECT_TRUE(static_cast<bool>(part)) << path;
  return part ? std::move(part.value()) : Bytes{};
}

/// The three records right before the sheet's BrtBeginAFilter, and every revision-uid record of the sheet.
struct FilterUid {
  Records before;
  Records uids;
};

FilterUid FilterUidOf(const Bytes& package, const std::string& path) {
  FilterUid out;
  const Records records = AsRecords(PartOf(package, path));
  for (std::size_t i = 0; i < records.size(); ++i) {
    if (records[i].first == kUid) {
      out.uids.push_back(records[i]);
    }
    if (records[i].first == kBeginAFilter && out.before.empty() && i >= 3U) {
      out.before.assign(records.begin() + static_cast<std::ptrdiff_t>(i - 3U),
                        records.begin() + static_cast<std::ptrdiff_t>(i));
    }
  }
  return out;
}

/// The start tag of the sheet's `<autoFilter>`.
std::string FilterTag(const Bytes& package, const std::string& path) {
  const Bytes part = PartOf(package, path);
  const std::string xml(part.begin(), part.end());
  const std::size_t at = xml.find("<autoFilter ");
  return at == std::string::npos ? std::string() : xml.substr(at, xml.find_first_of("/>", at) - at);
}

/// The source each case is saved from. Excel computes a top-ten threshold and an above-average bound from the data
/// when it applies the filter, so those two cases start from its own `.xlsx` save, which carries them.
std::string SourceFile(const std::string& name) {
  return name == "top10" || name == "dynamic" ? name + ".xlsx" : name + "_src.xlsx";
}

AutoFilter SourceFilter(const std::string& name) {
  auto loaded = read_ooxml(SpanOf(ReadFile(Fixture(SourceFile(name)))));
  EXPECT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  if (!loaded || loaded.value().workbook.sheet(0).auto_filter() == nullptr) {
    ADD_FAILURE() << "no sheet AutoFilter in " << name;
    return AutoFilter{};
  }
  return *loaded.value().workbook.sheet(0).auto_filter();
}

const char* const kCases[] = {"values",  "calendar_type",     "filtered_rows_hidden", "custom_two", "top10",
                              "dynamic", "color_dxf",         "color_no_dxf",         "icon",       "phonetic_sort",
                              "x14_ext", "sort_beside_filter"};

TEST(XlsbParityAutoFilterTwins, BlockFromTheSourceMatchesExcel) {
  for (const char* name : kCases) {
    SCOPED_TRACE(name);
    Bytes out;
    EXPECT_EQ(emit_auto_filter_block(out, SourceFilter(name)), 0U);
    EXPECT_EQ(AsRecords(out), ExcelBlock(name));
  }
}

TEST(XlsbParityAutoFilterTwins, FilterKeepsItsRevisionUidBothWays) {
  const std::string stem = std::string(FORMULON_FIXTURES_DIR) + "/excel/auto_filter_kinds";
  const Bytes xlsb = ReadFile(stem + ".xlsb");
  const Bytes xlsx = ReadFile(stem + ".xlsx");
  auto from_xlsb = read_xlsb(SpanOf(xlsb));
  auto from_xlsx = read_ooxml(SpanOf(xlsx));
  ASSERT_TRUE(static_cast<bool>(from_xlsb)) << from_xlsb.error().message();
  ASSERT_TRUE(static_cast<bool>(from_xlsx)) << from_xlsx.error().message();
  auto xlsb_again = write_xlsb_with_result(from_xlsb.value().workbook);
  auto xlsb_crossed = write_xlsb_with_result(from_xlsx.value().workbook);
  auto xlsx_crossed = write_ooxml_with_result(from_xlsb.value().workbook);
  ASSERT_TRUE(static_cast<bool>(xlsb_again) && static_cast<bool>(xlsb_crossed) && static_cast<bool>(xlsx_crossed));
  for (const char* sheet : {"sheet1", "sheet2", "sheet3"}) {
    SCOPED_TRACE(sheet);
    const std::string bin = std::string("xl/worksheets/") + sheet + ".bin";
    const std::string xml = std::string("xl/worksheets/") + sheet + ".xml";
    const FilterUid expected = FilterUidOf(xlsb, bin);
    ASSERT_EQ(expected.before.size(), 3U);
    ASSERT_EQ(expected.before[1].first, kUid);
    EXPECT_EQ(FilterUidOf(xlsb_again.value().bytes, bin).before, expected.before);
    EXPECT_EQ(FilterUidOf(xlsb_again.value().bytes, bin).uids, expected.uids);
    EXPECT_EQ(FilterUidOf(xlsb_crossed.value().bytes, bin).before, expected.before);
    EXPECT_NE(FilterTag(xlsx, xml).find("xr:uid="), std::string::npos);
    EXPECT_EQ(FilterTag(xlsx_crossed.value().bytes, xml), FilterTag(xlsx, xml));
  }
}

TEST(XlsbParityAutoFilterTwins, ExcelBlockReadsBackToTheSameRecords) {
  for (const char* name : kCases) {
    SCOPED_TRACE(name);
    Bytes stream;
    for (const auto& rec : ExcelBlock(name)) {
      emit_record(stream, rec.first, ByteSpan{rec.second.data(), rec.second.size()});
    }
    ByteSpan cursor{stream.data(), stream.size()};
    auto begin = read_record(cursor);
    ASSERT_TRUE(static_cast<bool>(begin));
    auto filter = read_auto_filter_block(cursor, begin.value().payload);
    ASSERT_TRUE(static_cast<bool>(filter)) << filter.error().message();
    Bytes out;
    EXPECT_EQ(emit_auto_filter_block(out, filter.value()), 0U);
    EXPECT_EQ(AsRecords(out), AsRecords(stream));
  }
}

TEST(XlsbParityAutoFilterTwins, AlternateSortMethodReadsAsStroke) {
  // Excel saves a pinYin sort with the alternate-method bit and reads that bit back as stroke.
  Bytes stream;
  for (const auto& rec : ExcelBlock("phonetic_sort")) {
    emit_record(stream, rec.first, ByteSpan{rec.second.data(), rec.second.size()});
  }
  ByteSpan cursor{stream.data(), stream.size()};
  auto begin = read_record(cursor);
  ASSERT_TRUE(static_cast<bool>(begin));
  auto filter = read_auto_filter_block(cursor, begin.value().payload);
  ASSERT_TRUE(static_cast<bool>(filter)) << filter.error().message();
  ASSERT_TRUE(filter.value().sort.has_value());
  EXPECT_EQ(filter.value().sort->sort_method, SortMethod::kStroke);
}

bool IsFilterRecord(std::uint16_t type) {
  return (type >= kBeginAFilter && type <= kBrtAFilterDateGroupItem) ||
         (type >= kBrtBeginSortState && type <= kBrtEndSortState) ||
         type == static_cast<std::uint16_t>(XlsbRecordType::BrtWsProp);
}

/// The first worksheet's BrtWsProp and AutoFilter / sort-state records, in stream order.
Records FilterRecords(const Bytes& package) {
  ZipReader zip;
  EXPECT_TRUE(static_cast<bool>(zip.open(SpanOf(package))));
  auto part = zip.read_entry("xl/worksheets/sheet1.bin");
  EXPECT_TRUE(static_cast<bool>(part));
  Records out;
  if (part) {
    for (auto& rec : AsRecords(part.value())) {
      if (IsFilterRecord(rec.first)) {
        out.push_back(std::move(rec));
      }
    }
  }
  return out;
}

TEST(XlsbParityAutoFilterEdit, SavedSheetMatchesExcel) {
  for (const char* name : kCases) {
    SCOPED_TRACE(name);
    const Bytes excel = ReadFile(Fixture(std::string(name) + ".xlsb"));
    auto loaded = read_ooxml(SpanOf(ReadFile(Fixture(SourceFile(name)))));
    ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
    auto saved = write_xlsb_with_result(loaded.value().workbook);
    ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
    EXPECT_EQ(FilterRecords(saved.value().bytes), FilterRecords(excel));
    EXPECT_EQ(unwritten_auto_filter_settings(loaded.value().workbook.sheet(0)), 0U);
    // The Excel save reads into the model and writes back the same records.
    auto reread = read_xlsb(SpanOf(excel));
    ASSERT_TRUE(static_cast<bool>(reread)) << reread.error().message();
    EXPECT_NE(reread.value().workbook.sheet(0).auto_filter(), nullptr);
    auto resaved = write_xlsb_with_result(reread.value().workbook);
    ASSERT_TRUE(static_cast<bool>(resaved)) << resaved.error().message();
    EXPECT_EQ(FilterRecords(resaved.value().bytes), FilterRecords(excel));
  }
}

TEST(XlsbParityAutoFilterTwins, UnmeasuredCriteriaStayUnwritten) {
  // Excel keeps one value of three custom criteria and writes bounds it computes from the data; neither is in the
  // model, so each filter is reported as lost.
  {
    Bytes out;
    EXPECT_GT(emit_auto_filter_block(out, SourceFilter("custom_three")), 0U);
  }
  for (const char* name : {"top10_src.xlsx", "dynamic_src.xlsx"}) {
    SCOPED_TRACE(name);
    auto loaded = read_ooxml(SpanOf(ReadFile(Fixture(name))));
    ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
    EXPECT_GT(unwritten_auto_filter_settings(loaded.value().workbook.sheet(0)), 0U);
  }
}

/// Each worksheet part of a package, keyed by sheet name through the workbook's bundle records and relationships.
std::vector<std::pair<std::string, Bytes>> SheetParts(const Bytes& package) {
  std::vector<std::pair<std::string, Bytes>> out;
  ZipReader zip;
  EXPECT_TRUE(static_cast<bool>(zip.open(SpanOf(package))));
  auto book = zip.read_entry("xl/workbook.bin");
  auto rels = zip.read_entry("xl/_rels/workbook.bin.rels");
  EXPECT_TRUE(book && rels);
  if (!book || !rels) {
    return out;
  }
  const std::string rel_xml(rels.value().begin(), rels.value().end());
  for (const FramedRecord& rec : split_records(book.value())) {
    if (rec.type != static_cast<std::uint16_t>(XlsbRecordType::BrtBundleSh)) {
      continue;
    }
    ByteSpan payload = rec.payload;
    (void)read_u32(payload);
    (void)read_u32(payload);
    auto rel_id = read_xlnullablewidestring(payload);
    auto name = read_xlwidestring(payload);
    EXPECT_TRUE(rel_id && name);
    if (!rel_id || !name) {
      continue;
    }
    const std::size_t at = rel_xml.find("Id=\"" + rel_id.value() + "\"");
    const std::size_t open = at == std::string::npos ? at : rel_xml.rfind('<', at);
    const std::size_t target = open == std::string::npos ? open : rel_xml.find("Target=\"", open);
    EXPECT_NE(target, std::string::npos) << rel_id.value();
    if (target == std::string::npos) {
      continue;
    }
    const std::size_t begin = target + 8U;
    std::string path = rel_xml.substr(begin, rel_xml.find('"', begin) - begin);
    path = path.rfind("/xl/", 0) == 0 ? path.substr(1) : "xl/" + path;
    auto part = zip.read_entry(path);
    EXPECT_TRUE(static_cast<bool>(part)) << path;
    if (part) {
      out.emplace_back(name.value(), std::move(part.value()));
    }
  }
  return out;
}

/// A part's BrtWsProp and AutoFilter / sort-state records, the future records inside the AutoFilter included, as
/// `type:hex` lines, which keep a failure readable.
std::vector<std::string> PartFilterRecords(const Bytes& part) {
  static const char kHex[] = "0123456789abcdef";
  std::vector<std::string> out;
  bool in_filter = false;
  for (auto& rec : AsRecords(part)) {
    in_filter = in_filter || rec.first == kBeginAFilter;
    const bool kept = in_filter || IsFilterRecord(rec.first);
    in_filter = in_filter && rec.first != kBrtEndAFilter;
    if (!kept) {
      continue;
    }
    // Excel leaves the numeric slot of a text or non-blank criterion uninitialised.
    if (rec.first == kBrtCustomFilter && rec.second.size() >= 10U && rec.second[0] != 0x04U) {
      std::fill(rec.second.begin() + 2, rec.second.begin() + 10, std::uint8_t{0});
    }
    std::string line = std::to_string(rec.first) + ":";
    for (const std::uint8_t byte : rec.second) {
      line.push_back(kHex[byte >> 4U]);
      line.push_back(kHex[byte & 0x0FU]);
    }
    out.push_back(std::move(line));
  }
  return out;
}

TEST(XlsbParityAutoFilterKinds, EveryWrittenKindMatchesExcel) {
  // Excel's .xlsb save of the AutoFilter kinds book, sheet by sheet against ours from its .xlsx.
  const std::string root = std::string(FORMULON_FIXTURES_DIR) + "/excel/auto_filter_kinds";
  const Bytes excel = ReadFile(root + ".xlsb");
  auto loaded = read_ooxml(SpanOf(ReadFile(root + ".xlsx")));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  const Workbook& book = loaded.value().workbook;
  auto saved = write_xlsb_with_result(book);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  const auto ours = SheetParts(saved.value().bytes);
  const auto theirs = SheetParts(excel);
  ASSERT_EQ(ours.size(), book.sheet_count());
  ASSERT_EQ(theirs.size(), book.sheet_count());
  std::size_t compared = 0;
  for (std::size_t i = 0; i < book.sheet_count(); ++i) {
    SCOPED_TRACE(ours[i].first);
    ASSERT_EQ(ours[i].first, theirs[i].first);
    EXPECT_EQ(unwritten_auto_filter_settings(book.sheet(i)), 0U);
    EXPECT_EQ(PartFilterRecords(ours[i].second), PartFilterRecords(theirs[i].second));
    ++compared;
  }
  EXPECT_GE(compared, 50U);
}

TEST(XlsbParityAutoFilterKinds, ExcelSaveWritesBackUnchanged) {
  const Bytes excel = ReadFile(std::string(FORMULON_FIXTURES_DIR) + "/excel/auto_filter_kinds.xlsb");
  auto loaded = read_xlsb(SpanOf(excel));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  auto saved = write_xlsb_with_result(loaded.value().workbook);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  const auto ours = SheetParts(saved.value().bytes);
  const auto theirs = SheetParts(excel);
  ASSERT_EQ(ours.size(), theirs.size());
  for (std::size_t i = 0; i < ours.size(); ++i) {
    SCOPED_TRACE(theirs[i].first);
    EXPECT_EQ(PartFilterRecords(ours[i].second), PartFilterRecords(theirs[i].second));
  }
}

/// The AutoFilter block of the named sheet in Excel's save of the AutoFilter kinds book.
Records KindsSheetBlock(const std::string& sheet) {
  Records out;
  for (const auto& [name, part] :
       SheetParts(ReadFile(std::string(FORMULON_FIXTURES_DIR) + "/excel/auto_filter_kinds.xlsb"))) {
    if (name != sheet) {
      continue;
    }
    bool inside = false;
    for (auto& rec : AsRecords(part)) {
      inside = inside || rec.first == kBeginAFilter;
      if (inside) {
        out.push_back(std::move(rec));
        if (out.back().first == kBrtEndAFilter) {
          break;
        }
      }
    }
  }
  EXPECT_FALSE(out.empty()) << sheet;
  return out;
}

Expected<AutoFilter, Error> ReadBlock(const Records& records) {
  Bytes stream;
  for (const auto& rec : records) {
    emit_record(stream, rec.first, ByteSpan{rec.second.data(), rec.second.size()});
  }
  ByteSpan cursor{stream.data(), stream.size()};
  auto begin = read_record(cursor);
  EXPECT_TRUE(static_cast<bool>(begin));
  return read_auto_filter_block(cursor, begin.value().payload);
}

TEST(XlsbParityAutoFilterRichDateGroups, ExcelBlockReadsAsRichGroupsAndWritesBackTheSameRecords) {
  struct Case {
    const char* sheet;
    DateGroupItem item;
  };
  const Case cases[] = {
      {"dgi_year_2024", {2024, 1, 1, 0, 0, 0, DateTimeGrouping::kYear}},
      {"dgi_month_2025_03", {2025, 3, 1, 0, 0, 0, DateTimeGrouping::kMonth}},
      {"dgi_day_2024_01_15", {2024, 1, 15, 0, 0, 0, DateTimeGrouping::kDay}},
      {"dgi_hour_2025_03_03_12", {2025, 3, 3, 12, 0, 0, DateTimeGrouping::kHour}},
  };
  for (const Case& c : cases) {
    SCOPED_TRACE(c.sheet);
    const Records excel = KindsSheetBlock(c.sheet);
    auto filter = ReadBlock(excel);
    ASSERT_TRUE(static_cast<bool>(filter)) << filter.error().message();
    ASSERT_EQ(filter.value().columns.size(), 1U);
    const ValueFilters& values = filter.value().columns[0].values;
    EXPECT_EQ(filter.value().columns[0].kind, FilterKind::kValues);
    EXPECT_FALSE(values.plain_date_groups);
    ASSERT_EQ(values.date_groups.size(), 1U);
    const DateGroupItem& got = values.date_groups[0];
    EXPECT_EQ(got.year, c.item.year);
    EXPECT_EQ(got.month, c.item.month);
    EXPECT_EQ(got.day, c.item.day);
    EXPECT_EQ(got.hour, c.item.hour);
    EXPECT_EQ(got.grouping, c.item.grouping);
    Bytes out;
    EXPECT_EQ(emit_auto_filter_block(out, filter.value()), 0U);
    EXPECT_EQ(AsRecords(out), excel);
  }
}

/// Excel's records for the dgi_year_2024 column with `xlrd2:filter` values "x" and "abcde" beside the year: the
/// date-groups-only block with one 5083 per value after the filters begin, byte for byte as Excel saves it.
Records ExcelTextValuesBeside() {
  Records excel = KindsSheetBlock("dgi_year_2024");
  const auto begin =
      std::find_if(excel.begin(), excel.end(), [](const auto& rec) { return rec.first == kRichFiltersBegin; });
  EXPECT_NE(begin, excel.end());
  const Records values = {
      {kRichFilterValue, {0x00, 0x00, 0x00, 0x00, 0x00, 0xFF, 0xFF, 0xFF, 0xFF, 0x01, 0x00, 0x00, 0x00, 0x78, 0x00}},
      {kRichFilterValue, {0x00, 0x00, 0x00, 0x00, 0x00, 0xFF, 0xFF, 0xFF, 0xFF, 0x05, 0x00, 0x00,
                          0x00, 0x61, 0x00, 0x62, 0x00, 0x63, 0x00, 0x64, 0x00, 0x65, 0x00}},
  };
  excel.insert(begin + 1, values.begin(), values.end());
  return excel;
}

TEST(XlsbParityAutoFilterRichDateGroups, TextValuesBesideThemReadAndWriteBackAsExcelWrites) {
  const Records excel = ExcelTextValuesBeside();
  auto filter = ReadBlock(excel);
  ASSERT_TRUE(static_cast<bool>(filter)) << filter.error().message();
  ASSERT_EQ(filter.value().columns.size(), 1U);
  const ValueFilters& values = filter.value().columns[0].values;
  EXPECT_FALSE(values.plain_date_groups);
  EXPECT_EQ(values.values, (std::vector<std::string>{"x", "abcde"}));
  ASSERT_EQ(values.date_groups.size(), 1U);
  EXPECT_EQ(values.date_groups[0].year, 2024);
  Bytes out;
  EXPECT_EQ(emit_auto_filter_block(out, filter.value()), 0U);
  EXPECT_EQ(AsRecords(out), excel);
}

TEST(XlsbParityAutoFilterRichDateGroups, AnotherTextValueShapeIsOutsideTheModel) {
  const Records excel = ExcelTextValuesBeside();
  const auto at = static_cast<std::size_t>(
      std::find_if(excel.begin(), excel.end(), [](const auto& rec) { return rec.first == kRichFilterValue; }) -
      excel.begin());
  ASSERT_LT(at, excel.size());
  std::vector<std::pair<const char*, Records>> variants;
  variants.emplace_back("value lead not zero", excel);
  variants.back().second[at].second[0] = 1U;
  variants.emplace_back("value pad not zero", excel);
  variants.back().second[at].second[4] = 1U;
  variants.emplace_back("value nil not ~0", excel);
  variants.back().second[at].second[5] = 0U;
  variants.emplace_back("bytes after the string", excel);
  variants.back().second[at].second.push_back(0U);
  // Every cut inside the zero word, zero byte and nil word before the string.
  for (std::size_t size = 0; size < 9U; ++size) {
    variants.emplace_back("short value head", excel);
    variants.back().second[at].second.resize(size);
  }
  for (const auto& [what, records] : variants) {
    SCOPED_TRACE(what);
    SCOPED_TRACE(records[at].second.size());
    auto filter = ReadBlock(records);
    ASSERT_FALSE(static_cast<bool>(filter));
    EXPECT_EQ(filter.error().code, FormulonErrorCode::kIoXlsbUnknownRecord);
    EXPECT_EQ(filter.error().message(), "xlsb AutoFilter carries a record outside the model");
  }
}

TEST(XlsbParityAutoFilterRichDateGroups, AnotherShapeIsOutsideTheModel) {
  const Records excel = KindsSheetBlock("dgi_month_2025_03");
  std::size_t frt = 0;
  std::size_t filters = 0;
  std::size_t item = 0;
  std::size_t column_end = 0;
  for (std::size_t i = 0; i < excel.size(); ++i) {
    frt = frt == 0U && excel[i].first == kFrtBegin ? i : frt;
    filters = excel[i].first == kRichFiltersBegin ? i : filters;
    item = excel[i].first == kRichFilterDateGroup ? i : item;
    column_end = excel[i].first == kRichFilterColumnEnd ? i : column_end;
  }
  ASSERT_TRUE(frt != 0U && filters != 0U && item != 0U && column_end != 0U);
  std::vector<std::pair<const char*, Records>> variants;
  variants.emplace_back("filters begin not zero", excel);
  variants.back().second[filters].second[0] = 1U;
  variants.emplace_back("item lead not zero", excel);
  variants.back().second[item].second[0] = 1U;
  variants.emplace_back("item trail not ~0", excel);
  variants.back().second[item].second.back() = 0U;
  variants.emplace_back("another FRT version", excel);
  variants.back().second[frt].second[0] = 4U;
  variants.emplace_back("no column end", excel);
  variants.back().second.erase(variants.back().second.begin() + static_cast<std::ptrdiff_t>(column_end));
  for (const auto& [what, records] : variants) {
    SCOPED_TRACE(what);
    auto filter = ReadBlock(records);
    ASSERT_FALSE(static_cast<bool>(filter));
    EXPECT_EQ(filter.error().code, FormulonErrorCode::kIoXlsbUnknownRecord);
  }
}

TEST(XlsbParityAutoFilterRichDateGroups, BlankOrCalendarBesideThemIsDroppedAsExcelSaves) {
  AutoFilter filter;
  filter.range = MergeRange{0, 0, 9, 0};
  FilterColumn col;
  col.kind = FilterKind::kValues;
  col.values.date_groups.push_back({2024, 1, 1, 0, 0, 0, DateTimeGrouping::kYear});
  filter.columns = {col};
  Bytes alone;
  EXPECT_EQ(emit_auto_filter_block(alone, filter), 0U);
  for (int variant = 0; variant < 2; ++variant) {
    SCOPED_TRACE(variant);
    FilterColumn c = col;
    c.values.blank = variant == 0;
    c.values.calendar_type = variant == 1 ? "japan" : "";
    filter.columns = {c};
    Bytes out;
    EXPECT_EQ(emit_auto_filter_block(out, filter), 0U);
    EXPECT_EQ(AsRecords(out), AsRecords(alone));
  }
}

TEST(XlsbParityAutoFilterDateGroups, EveryPlainGroupingMatchesExcel) {
  // One sheet per grouping, year through second, each a plain `<filters><dateGroupItem>`.
  const Bytes excel = ReadFile(Fixture("date_group_plain.xlsb"));
  auto loaded = read_ooxml(SpanOf(ReadFile(Fixture("date_group_plain_src.xlsx"))));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  const Workbook& book = loaded.value().workbook;
  auto saved = write_xlsb_with_result(book);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  auto reread = read_xlsb(SpanOf(excel));
  ASSERT_TRUE(static_cast<bool>(reread)) << reread.error().message();
  auto resaved = write_xlsb_with_result(reread.value().workbook);
  ASSERT_TRUE(static_cast<bool>(resaved)) << resaved.error().message();
  const auto ours = SheetParts(saved.value().bytes);
  const auto theirs = SheetParts(excel);
  const auto back = SheetParts(resaved.value().bytes);
  ASSERT_EQ(book.sheet_count(), 6U);
  ASSERT_EQ(ours.size(), book.sheet_count());
  ASSERT_EQ(theirs.size(), book.sheet_count());
  ASSERT_EQ(back.size(), book.sheet_count());
  // Excel's own .xlsx save keeps the plain form, which the model writes back as read.
  const Bytes twin_package = ReadFile(Fixture("date_group_plain.xlsx"));
  auto twin = read_ooxml(SpanOf(twin_package));
  ASSERT_TRUE(static_cast<bool>(twin)) << twin.error().message();
  ZipReader twin_zip;
  ASSERT_TRUE(static_cast<bool>(twin_zip.open(SpanOf(twin_package))));
  for (std::size_t i = 0; i < book.sheet_count(); ++i) {
    SCOPED_TRACE(theirs[i].first);
    EXPECT_EQ(unwritten_auto_filter_settings(book.sheet(i)), 0U);
    EXPECT_EQ(PartFilterRecords(ours[i].second), PartFilterRecords(theirs[i].second));
    EXPECT_EQ(PartFilterRecords(back[i].second), PartFilterRecords(theirs[i].second));
    const AutoFilter* from_xlsb = reread.value().workbook.sheet(i).auto_filter();
    const AutoFilter* from_xlsx = twin.value().workbook.sheet(i).auto_filter();
    ASSERT_NE(from_xlsb, nullptr);
    ASSERT_NE(from_xlsx, nullptr);
    EXPECT_TRUE(from_xlsx->columns.at(0).values.plain_date_groups);
    auto sheet_xml = twin_zip.read_entry("xl/worksheets/sheet" + std::to_string(i + 1U) + ".xml");
    ASSERT_TRUE(static_cast<bool>(sheet_xml));
    const std::string text(sheet_xml.value().begin(), sheet_xml.value().end());
    const std::size_t begin = text.find("<autoFilter");
    const std::size_t end = text.find("</autoFilter>");
    ASSERT_NE(begin, std::string::npos);
    ASSERT_NE(end, std::string::npos);
    EXPECT_EQ(serialize_auto_filter(*from_xlsx), text.substr(begin, end + 13U - begin));
    // The authored source carries no revision uid.
    AutoFilter without_uid = *from_xlsb;
    without_uid.extra_attrs.clear();
    EXPECT_EQ(serialize_auto_filter(without_uid), serialize_auto_filter(*book.sheet(i).auto_filter()));
  }
}

// A short date-group item, dynamic filter or sort condition refuses with the read error of the first field it cuts.
TEST(XlsbParityAutoFilterTruncation, AShortFixedRecordGivesItsFirstCutFieldsError) {
  struct Case {
    const char* fixture;
    std::uint16_t type;
    std::vector<std::size_t> widths;
  };
  const Case cases[] = {
      {"date_group_plain", kBrtAFilterDateGroupItem, {2, 2, 4, 2, 2, 2, 2, 4, 4}},
      {"dynamic", kBrtDynamicFilter, {4, 1, 8, 8}},
      {"phonetic_sort", kBrtBeginSortCond, {2, 4, 4, 4, 4, 4, 4}},
  };
  for (const Case& c : cases) {
    SCOPED_TRACE(c.fixture);
    const Records excel = ExcelBlock(c.fixture);
    const auto at = std::find_if(excel.begin(), excel.end(), [&c](const auto& rec) { return rec.first == c.type; });
    ASSERT_NE(at, excel.end());
    const std::size_t full = static_cast<std::size_t>(at - excel.begin());
    ASSERT_TRUE(static_cast<bool>(ReadBlock(excel)));
    for (std::size_t size = 0; size < excel[full].second.size(); ++size) {
      SCOPED_TRACE(size);
      const std::string expected = CutFieldMessage(c.widths, size);
      if (expected.empty()) {
        break;
      }
      Records cut = excel;
      cut[full].second.resize(size);
      auto filter = ReadBlock(cut);
      ASSERT_FALSE(static_cast<bool>(filter));
      EXPECT_EQ(filter.error().code, FormulonErrorCode::kIoXlsbRecordTruncated);
      EXPECT_EQ(filter.error().message(), expected);
    }
  }
}

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
