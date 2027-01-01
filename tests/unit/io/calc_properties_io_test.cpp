#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <fstream>
#include <iterator>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/protection_records.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_writer.h"
#include "io/xlsb/workbook_props_records.h"
#include "io/xlsb/writer.h"
#include "io/xml_escape.h"
#include "io/zip_reader.h"
#include "support/xlsb_package_validator.h"
#include "workbook.h"
#include "xlsb/zip_repack_helpers.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon {
namespace io {
namespace {

using Bytes = std::vector<std::uint8_t>;

constexpr std::uint16_t kBrtFileVersion = 128;
constexpr std::uint16_t kBrtCalcProp = 157;
constexpr std::uint16_t kBrtEndBook = 132;
constexpr std::uint16_t kFrtBegin = 35;
constexpr std::uint16_t kFrtEnd = 36;
constexpr std::uint16_t kBeginCalcFeatures = 5095;
constexpr std::uint16_t kCalcFeature = 5097;
constexpr std::uint16_t kEndCalcFeatures = 5096;
constexpr std::uint16_t kWorkbookCompatibilityVersion = 5135;
constexpr std::uint32_t kCalcFeaturesFrt = 0x00001100U;
constexpr std::uint32_t kCompatibilityVersionFrt = 0x0002004DU;
constexpr std::string_view kCalcFeaturesUri = "{B58B0392-4F1F-4190-BB64-5DF3571DCE5F}";
constexpr std::string_view kBookViewExtUri = "{00000000-0000-0000-0000-00000000F00D}";
constexpr char kUdfCallsXlsx[] = "excel/host_functions/excel_saved/udf_calls.xlsx";
constexpr char kUdfCallsXlsb[] = "excel/host_functions/excel_saved/udf_calls.xlsb";

Bytes ReadFixture(const std::string& relative) {
  std::ifstream in(std::string(FORMULON_FIXTURES_DIR) + "/" + relative, std::ios::binary);
  return Bytes(std::istreambuf_iterator<char>(in), std::istreambuf_iterator<char>());
}

ByteSpan SpanOf(const Bytes& bytes) {
  return ByteSpan{bytes.data(), bytes.size()};
}

Bytes StringBytes(const std::string& text) {
  return Bytes(text.begin(), text.end());
}

std::optional<Bytes> ZipEntry(const Bytes& package, const char* name) {
  ZipReader zip;
  if (!zip.open(SpanOf(package)) || !zip.has_entry(name)) {
    return std::nullopt;
  }
  auto bytes = zip.read_entry(name);
  if (!bytes) {
    return std::nullopt;
  }
  return std::move(bytes.value());
}

std::string EntryText(const Bytes& package, const char* name) {
  const std::optional<Bytes> bytes = ZipEntry(package, name);
  if (!bytes) {
    return {};
  }
  return std::string(bytes->begin(), bytes->end());
}

std::string Element(const std::string& xml, const std::string& name) {
  const std::string opening = "<" + name;
  const std::size_t start = xml.find(opening);
  if (start == std::string::npos) {
    return {};
  }
  const std::size_t open_end = xml.find('>', start + opening.size());
  if (open_end == std::string::npos) {
    return {};
  }
  if (open_end > start && xml[open_end - 1U] == '/') {
    return xml.substr(start, open_end - start + 1U);
  }
  const std::string closing = "</" + name + ">";
  const std::size_t close = xml.find(closing, open_end + 1U);
  return close == std::string::npos ? std::string() : xml.substr(start, close + closing.size() - start);
}

std::string ExtByUri(const std::string& ext_list, std::string_view uri) {
  const std::size_t uri_at = ext_list.find(uri);
  if (uri_at == std::string::npos) {
    return {};
  }
  const std::size_t start = ext_list.rfind("<ext ", uri_at);
  if (start == std::string::npos) {
    return {};
  }
  const std::size_t tag_end = ext_list.find('>', start);
  if (tag_end != std::string::npos && tag_end > start && ext_list[tag_end - 1U] == '/') {
    return ext_list.substr(start, tag_end + 1U - start);
  }
  const std::size_t close = ext_list.find("</ext>", uri_at);
  return close == std::string::npos ? std::string() : ext_list.substr(start, close + 6U - start);
}

std::string RootExtList(const std::string& xml) {
  const std::string book_views = Element(xml, "bookViews");
  const std::size_t book_views_at = xml.find("<bookViews");
  const std::size_t book_views_end =
      book_views_at == std::string::npos ? std::string::npos : book_views_at + book_views.size();
  for (std::size_t at = xml.find("<extLst"); at != std::string::npos; at = xml.find("<extLst", at + 1U)) {
    if (book_views_at != std::string::npos && at >= book_views_at && at < book_views_end) {
      continue;
    }
    const std::size_t close = xml.find("</extLst>", at);
    if (close != std::string::npos) {
      return xml.substr(at, close + 9U - at);
    }
  }
  return {};
}

std::vector<std::string> ExtUris(const std::string& ext_list) {
  std::vector<std::string> out;
  for (std::size_t at = ext_list.find("<ext "); at != std::string::npos; at = ext_list.find("<ext ", at + 1U)) {
    const std::size_t uri = ext_list.find("uri=\"", at);
    const std::size_t end_tag = ext_list.find('>', at);
    if (uri == std::string::npos || end_tag == std::string::npos || uri > end_tag) {
      continue;
    }
    const std::size_t begin = uri + 5U;
    const std::size_t end = ext_list.find('"', begin);
    if (end != std::string::npos && end < end_tag) {
      out.push_back(ext_list.substr(begin, end - begin));
    }
  }
  return out;
}

Workbook LoadXlsx(const Bytes& bytes) {
  auto read = read_ooxml(SpanOf(bytes));
  EXPECT_TRUE(static_cast<bool>(read)) << (read ? "" : read.error().message());
  return read ? std::move(read.value().workbook) : Workbook::create_empty();
}

Workbook LoadXlsb(const Bytes& bytes) {
  auto read = xlsb::read_xlsb(SpanOf(bytes));
  EXPECT_TRUE(static_cast<bool>(read)) << (read ? "" : read.error().message());
  return read ? std::move(read.value().workbook) : Workbook::create_empty();
}

Bytes SaveXlsx(const Workbook& workbook) {
  auto saved = write_ooxml(workbook);
  EXPECT_TRUE(static_cast<bool>(saved)) << (saved ? "" : saved.error().message());
  return saved ? std::move(saved.value()) : Bytes{};
}

Bytes SaveXlsb(const Workbook& workbook) {
  auto saved = xlsb::write_xlsb(workbook);
  EXPECT_TRUE(static_cast<bool>(saved)) << (saved ? "" : saved.error().message());
  return saved ? std::move(saved.value()) : Bytes{};
}

struct RecordData {
  std::uint16_t type = 0;
  Bytes payload;
};

std::vector<RecordData> WorkbookRecords(const Bytes& package) {
  const std::optional<Bytes> binary = ZipEntry(package, "xl/workbook.bin");
  if (!binary) {
    ADD_FAILURE() << "package has no xl/workbook.bin";
    return {};
  }
  std::vector<RecordData> out;
  for (const xlsb::FramedRecord& record : xlsb::split_records(*binary)) {
    out.push_back(RecordData{record.type, Bytes(record.payload.data, record.payload.data + record.payload.size)});
  }
  return out;
}

Bytes EncodeRecords(const std::vector<RecordData>& records) {
  Bytes out;
  for (const RecordData& record : records) {
    xlsb::emit_record(out, record.type, record.payload);
  }
  return out;
}

Bytes RepackWorkbookRecords(const Bytes& package, const std::vector<RecordData>& records) {
  return xlsb::RepackWithEntries(package, {{"xl/workbook.bin", EncodeRecords(records)}});
}

std::vector<Bytes> Payloads(const std::vector<RecordData>& records, std::uint16_t type) {
  std::vector<Bytes> out;
  for (const RecordData& record : records) {
    if (record.type == type) {
      out.push_back(record.payload);
    }
  }
  return out;
}

std::size_t IndexOf(const std::vector<RecordData>& records, std::uint16_t type) {
  const auto found =
      std::find_if(records.begin(), records.end(), [type](const RecordData& record) { return record.type == type; });
  return found == records.end() ? records.size() : static_cast<std::size_t>(found - records.begin());
}

void ExpectSameRecords(const std::vector<RecordData>& expected, const std::vector<RecordData>& actual) {
  ASSERT_EQ(expected.size(), actual.size());
  for (std::size_t i = 0; i < expected.size(); ++i) {
    EXPECT_EQ(actual[i].type, expected[i].type) << "record index " << i;
    EXPECT_EQ(actual[i].payload, expected[i].payload) << "record index " << i;
  }
}

void ExpectCalcPropEqualExceptThreadCount(const std::vector<RecordData>& expected,
                                          const std::vector<RecordData>& actual) {
  const std::vector<Bytes> a = Payloads(expected, kBrtCalcProp);
  const std::vector<Bytes> b = Payloads(actual, kBrtCalcProp);
  ASSERT_EQ(a.size(), 1U);
  ASSERT_EQ(b.size(), 1U);
  ASSERT_EQ(a.front().size(), b.front().size());
  ASSERT_GE(a.front().size(), 24U);
  for (std::size_t i = 0; i < a.front().size(); ++i) {
    if (i < 20U || i >= 24U) {
      EXPECT_EQ(a.front()[i], b.front()[i]) << "payload byte " << i;
    }
  }
}

std::vector<std::string> ExpectedCalcFeatures() {
  return {"microsoft.com:RD",     "microsoft.com:Single",    "microsoft.com:FV",          "microsoft.com:CNMTM",
          "microsoft.com:LET_WF", "microsoft.com:LAMBDA_WF", "microsoft.com:ARRAYTEXT_WF"};
}

Bytes ExpectedDefaultFileVersionPayload() {
  Bytes payload(16U, 0U);
  xlsb::emit_xlwidestring(payload, "xl");
  xlsb::emit_xlwidestring(payload, "7");
  xlsb::emit_xlwidestring(payload, "7");
  xlsb::emit_xlwidestring(payload, "10628");
  return payload;
}

std::string ReplaceOnce(std::string text, const std::string& from, const std::string& to) {
  const std::size_t at = text.find(from);
  if (at == std::string::npos) {
    ADD_FAILURE() << "missing replacement text: " << from;
    return text;
  }
  text.replace(at, from.size(), to);
  return text;
}

Bytes RepackWorkbookXml(const Bytes& package, const std::string& xml) {
  return xlsb::RepackWithEntries(package, {{"xl/workbook.xml", StringBytes(xml)}});
}

std::pair<std::size_t, std::size_t> CalcFeaturesBlockRange(const std::vector<RecordData>& records) {
  const std::size_t begin_record = IndexOf(records, kBeginCalcFeatures);
  if (begin_record == records.size() || begin_record == 0U) {
    return {records.size(), records.size()};
  }
  for (std::size_t end = begin_record + 1U; end < records.size(); ++end) {
    if (records[end].type == kFrtEnd) {
      return {begin_record - 1U, end + 1U};
    }
  }
  return {begin_record - 1U, records.size()};
}

std::vector<RecordData> CalcFeaturesBlock(const std::vector<RecordData>& records) {
  const std::pair<std::size_t, std::size_t> range = CalcFeaturesBlockRange(records);
  if (range.first == records.size() || records[range.second - 1U].type != kFrtEnd) {
    return {};
  }
  return std::vector<RecordData>(records.begin() + static_cast<std::ptrdiff_t>(range.first),
                                 records.begin() + static_cast<std::ptrdiff_t>(range.second));
}

void ExpectSameXlsxCalcProperties(const std::string& actual_xml, const std::string& expected_xml, int caller_line) {
  ::testing::ScopedTrace trace(__FILE__, caller_line, "XLSX calculation properties");
  EXPECT_EQ(Element(actual_xml, "fileVersion"), Element(expected_xml, "fileVersion"));
  EXPECT_EQ(Element(actual_xml, "calcPr"), Element(expected_xml, "calcPr"));
  EXPECT_EQ(ExtByUri(RootExtList(actual_xml), kCalcFeaturesUri), ExtByUri(RootExtList(expected_xml), kCalcFeaturesUri));
}

std::vector<RecordData> MalformedCalcFeatures(const Bytes& source, const std::string& kind) {
  std::vector<RecordData> records = WorkbookRecords(source);
  const std::pair<std::size_t, std::size_t> range = CalcFeaturesBlockRange(records);
  if (range.first == records.size()) {
    ADD_FAILURE() << "source has no calc-features block";
    return records;
  }
  if (kind == "bad_header") {
    for (RecordData& record : records) {
      if (record.type == kCalcFeature) {
        if (record.payload.size() < 4U) {
          ADD_FAILURE() << "calc feature payload is shorter than its flags word";
          return records;
        }
        record.payload[0] = 1U;
        break;
      }
    }
  } else if (kind == "unterminated") {
    records.erase(std::remove_if(records.begin(), records.end(),
                                 [](const RecordData& record) { return record.type == kEndCalcFeatures; }),
                  records.end());
  } else if (kind == "duplicate") {
    const std::vector<RecordData> block(records.begin() + static_cast<std::ptrdiff_t>(range.first),
                                        records.begin() + static_cast<std::ptrdiff_t>(range.second));
    records.insert(records.begin() + static_cast<std::ptrdiff_t>(range.second), block.begin(), block.end());
  } else if (kind == "empty") {
    records.erase(std::remove_if(records.begin(), records.end(),
                                 [](const RecordData& record) { return record.type == kCalcFeature; }),
                  records.end());
  } else if (kind == "too_many") {
    std::vector<RecordData> block;
    Bytes version;
    xlsb::emit_u32(version, kCalcFeaturesFrt);
    block.push_back(RecordData{kFrtBegin, std::move(version)});
    block.push_back(RecordData{kBeginCalcFeatures, {}});
    for (std::uint32_t i = 0; i < 65U; ++i) {
      Bytes payload;
      xlsb::emit_u32(payload, 0U);
      xlsb::emit_xlwidestring(payload, "microsoft.com:feature_" + std::to_string(i));
      block.push_back(RecordData{kCalcFeature, std::move(payload)});
    }
    block.push_back(RecordData{kEndCalcFeatures, {}});
    block.push_back(RecordData{kFrtEnd, {}});
    records.erase(records.begin() + static_cast<std::ptrdiff_t>(range.first),
                  records.begin() + static_cast<std::ptrdiff_t>(range.second));
    records.insert(records.begin() + static_cast<std::ptrdiff_t>(range.first), block.begin(), block.end());
  } else if (kind == "nul_name") {
    for (RecordData& record : records) {
      if (record.type == kCalcFeature) {
        if (record.payload.size() < 10U) {
          ADD_FAILURE() << "calc feature payload is shorter than its first name code unit";
          return records;
        }
        // The payload begins with a u32 flags word, a u32 UTF-16 length, and the name.
        record.payload[8] = 0U;
        record.payload[9] = 0U;
        break;
      }
    }
  }
  return records;
}

std::uint32_t ReadU32(const Bytes& bytes, std::size_t offset) {
  if (offset + 4U > bytes.size()) {
    return 0U;
  }
  return xlsb::load_u32(bytes.data() + offset);
}

TEST(CalcFeaturesIo, XlsxExcelBookKeepsAllThreeItemsByteForByte) {
  const Bytes source = ReadFixture(kUdfCallsXlsx);
  const std::string source_xml = EntryText(source, "xl/workbook.xml");
  const Workbook workbook = LoadXlsx(source);
  const Bytes saved = SaveXlsx(workbook);
  const std::string saved_xml = EntryText(saved, "xl/workbook.xml");

  EXPECT_EQ(workbook.calc_features(), ExpectedCalcFeatures());
  EXPECT_EQ(Element(saved_xml, "fileVersion"), Element(source_xml, "fileVersion"));
  EXPECT_EQ(Element(saved_xml, "calcPr"), Element(source_xml, "calcPr"));
  EXPECT_EQ(Element(saved_xml, "extLst"), Element(source_xml, "extLst"));
}

TEST(CalcFeaturesIo, XlsbExcelBookKeepsAllThreeItems) {
  const Bytes source = ReadFixture(kUdfCallsXlsb);
  const std::vector<RecordData> source_records = WorkbookRecords(source);
  const Workbook workbook = LoadXlsb(source);
  const Bytes saved = SaveXlsb(workbook);
  const std::vector<RecordData> saved_records = WorkbookRecords(saved);

  EXPECT_EQ(Payloads(saved_records, kBrtFileVersion), Payloads(source_records, kBrtFileVersion));
  ASSERT_FALSE(CalcFeaturesBlock(source_records).empty());
  ExpectSameRecords(CalcFeaturesBlock(source_records), CalcFeaturesBlock(saved_records));
  ExpectCalcPropEqualExceptThreadCount(source_records, saved_records);
  EXPECT_TRUE(test::ValidateXlsbPackage(SpanOf(saved)).empty());
}

TEST(CalcFeaturesIo, XlsxToXlsbMatchesExcelsTwin) {
  const Workbook workbook = LoadXlsx(ReadFixture(kUdfCallsXlsx));
  const Bytes converted = SaveXlsb(workbook);
  const std::vector<RecordData> converted_records = WorkbookRecords(converted);
  const std::vector<RecordData> excel_records = WorkbookRecords(ReadFixture(kUdfCallsXlsb));

  EXPECT_EQ(Payloads(converted_records, kBrtFileVersion), Payloads(excel_records, kBrtFileVersion));
  ExpectCalcPropEqualExceptThreadCount(excel_records, converted_records);
  ASSERT_FALSE(CalcFeaturesBlock(excel_records).empty());
  ExpectSameRecords(CalcFeaturesBlock(excel_records), CalcFeaturesBlock(converted_records));
}

TEST(CalcFeaturesIo, XlsbToXlsxMatchesExcelsTwin) {
  const Workbook workbook = LoadXlsb(ReadFixture(kUdfCallsXlsb));
  const Bytes converted = SaveXlsx(workbook);
  const std::string converted_xml = EntryText(converted, "xl/workbook.xml");
  const std::string excel_xml = EntryText(ReadFixture(kUdfCallsXlsx), "xl/workbook.xml");

  ExpectSameXlsxCalcProperties(converted_xml, excel_xml, __LINE__);
}

TEST(CalcFeaturesIo, XlsxExtOrderIsKeptWithOtherExts) {
  const Bytes pivot_source = ReadFixture("copy_sheet/pivot_refresh_M2.xlsx");
  const std::string pivot_xml = EntryText(pivot_source, "xl/workbook.xml");
  const Bytes pivot_saved = SaveXlsx(LoadXlsx(pivot_source));
  const std::string pivot_saved_xml = EntryText(pivot_saved, "xl/workbook.xml");
  const std::vector<std::string> source_uris = ExtUris(RootExtList(pivot_xml));
  const std::vector<std::string> saved_uris = ExtUris(RootExtList(pivot_saved_xml));
  EXPECT_EQ(saved_uris, source_uris);
  ASSERT_EQ(source_uris.size(), 3U);
  EXPECT_EQ(source_uris[1], kCalcFeaturesUri);
  EXPECT_EQ(source_uris[2], "{D14903EA-33C4-47F7-8F05-3474C54BE107}");
  EXPECT_EQ(ExtByUri(RootExtList(pivot_saved_xml), kCalcFeaturesUri),
            ExtByUri(RootExtList(pivot_xml), kCalcFeaturesUri));

  const Bytes views_source = ReadFixture("excel/xlsb_parity/globals/bookview_extlst.xlsx");
  const std::string views_xml = EntryText(views_source, "xl/workbook.xml");
  const Bytes views_saved = SaveXlsx(LoadXlsx(views_source));
  const std::string views_saved_xml = EntryText(views_saved, "xl/workbook.xml");
  const std::string source_views = Element(views_xml, "bookViews");
  const std::string saved_views = Element(views_saved_xml, "bookViews");
  EXPECT_NE(ExtByUri(source_views, kBookViewExtUri), "");
  EXPECT_EQ(ExtByUri(saved_views, kBookViewExtUri), ExtByUri(source_views, kBookViewExtUri));
  EXPECT_EQ(ExtByUri(RootExtList(views_saved_xml), kCalcFeaturesUri),
            ExtByUri(RootExtList(views_xml), kCalcFeaturesUri));
}

// BrtCalcProp, the calc-features block, the Compatibility Version block and
// BrtEndBook, each present and in that relative order.
void ExpectCalcRecordOrder(const std::vector<RecordData>& records) {
  const std::size_t calc_prop = IndexOf(records, kBrtCalcProp);
  const std::pair<std::size_t, std::size_t> block = CalcFeaturesBlockRange(records);
  const std::size_t compatibility = IndexOf(records, kWorkbookCompatibilityVersion);
  const std::size_t end_book = IndexOf(records, kBrtEndBook);
  ASSERT_NE(calc_prop, records.size());
  ASSERT_NE(block.first, records.size());
  ASSERT_NE(block.second, records.size());
  ASSERT_GE(block.second - block.first, 5U);
  EXPECT_EQ(records[block.first].type, kFrtBegin);
  EXPECT_EQ(ReadU32(records[block.first].payload, 0U), kCalcFeaturesFrt);
  EXPECT_EQ(records[block.first + 1U].type, kBeginCalcFeatures);
  for (std::size_t i = block.first + 2U; i + 2U < block.second; ++i) {
    EXPECT_EQ(records[i].type, kCalcFeature) << "record index " << i;
  }
  EXPECT_EQ(records[block.second - 2U].type, kEndCalcFeatures);
  EXPECT_EQ(records[block.second - 1U].type, kFrtEnd);
  ASSERT_NE(compatibility, records.size());
  ASSERT_GT(compatibility, 0U);
  ASSERT_LT(compatibility + 1U, records.size());
  EXPECT_EQ(records[compatibility - 1U].type, kFrtBegin);
  EXPECT_EQ(ReadU32(records[compatibility - 1U].payload, 0U), kCompatibilityVersionFrt);
  EXPECT_EQ(records[compatibility + 1U].type, kFrtEnd);
  ASSERT_NE(end_book, records.size());
  EXPECT_LT(calc_prop, block.first);
  EXPECT_LT(block.second, compatibility);
  EXPECT_LT(compatibility, end_book);
}

TEST(CalcFeaturesIo, XlsbRecordOrderMatchesExcel) {
  const Bytes source = ReadFixture("excel/xlsb_pivot_base.xlsb");
  {
    SCOPED_TRACE("excel");
    ExpectCalcRecordOrder(WorkbookRecords(source));
  }
  const std::vector<RecordData> records = WorkbookRecords(SaveXlsb(LoadXlsb(source)));
  {
    SCOPED_TRACE("saved");
    ExpectCalcRecordOrder(records);
  }
}

TEST(CalcFeaturesIo, NewWorkbookWritesExcelsThreeItems) {
  const auto check_new_workbook = [](const Workbook& workbook, const std::string& xlsx_twin_path,
                                     const std::string& xlsb_twin_path) {
    const Bytes xlsx = SaveXlsx(workbook);
    const std::string xml = EntryText(xlsx, "xl/workbook.xml");
    const Bytes xlsx_twin = ReadFixture(xlsx_twin_path);
    const std::string twin_xml = EntryText(xlsx_twin, "xl/workbook.xml");
    EXPECT_EQ(Element(xml, "fileVersion"), Element(twin_xml, "fileVersion"));
    EXPECT_EQ(Element(xml, "calcPr"), "<calcPr calcId=\"191029\"/>");
    EXPECT_EQ(ExtByUri(RootExtList(xml), kCalcFeaturesUri), ExtByUri(RootExtList(twin_xml), kCalcFeaturesUri));

    const std::vector<RecordData> records = WorkbookRecords(SaveXlsb(workbook));
    const std::vector<RecordData> twin_records = WorkbookRecords(ReadFixture(xlsb_twin_path));
    EXPECT_EQ(Payloads(records, kBrtFileVersion), Payloads(twin_records, kBrtFileVersion));
    EXPECT_EQ(Payloads(records, kCalcFeature), Payloads(twin_records, kCalcFeature));
    const std::vector<Bytes> calc_props = Payloads(records, kBrtCalcProp);
    const std::vector<Bytes> twin_calc_props = Payloads(twin_records, kBrtCalcProp);
    ASSERT_EQ(calc_props.size(), 1U);
    ASSERT_EQ(twin_calc_props.size(), 1U);
    ASSERT_GE(twin_calc_props.front().size(), 24U);
    Bytes expected_calc_prop = twin_calc_props.front();
    expected_calc_prop[20] = 0x01U;
    expected_calc_prop[21] = 0U;
    expected_calc_prop[22] = 0U;
    expected_calc_prop[23] = 0U;
    EXPECT_EQ(calc_props.front(), expected_calc_prop);
    ExpectCalcRecordOrder(records);
  };

  const std::string win_xlsx = "excel/win/pivot_days_end/pivot_days_end.xlsx";
  const std::string win_xlsb = "excel/win/pivot_days_end/pivot_days_end.xlsb";
  const std::string mac_xlsx = kUdfCallsXlsx;
  const std::string mac_xlsb = kUdfCallsXlsb;
  check_new_workbook(Workbook::create(), win_xlsx, win_xlsb);
  Workbook empty = Workbook::create_empty();
  empty.add_sheet("Sheet1");
  check_new_workbook(empty, win_xlsx, win_xlsb);
  check_new_workbook(Workbook::create_for_profile(win_365_ja_jp_profile()), win_xlsx, win_xlsb);
  check_new_workbook(Workbook::create_for_profile(mac_365_ja_jp_profile()), mac_xlsx, mac_xlsb);
}

TEST(CalcFeaturesIo, NewWorkbookItemsSurviveAReload) {
  Workbook workbook = Workbook::create_for_profile(mac_365_ja_jp_profile());
  ASSERT_TRUE(static_cast<bool>(workbook.set_cell_formula(0U, 0U, 0U, "=1+1")));
  ASSERT_TRUE(static_cast<bool>(workbook.recalc(eval::default_registry())));
  const std::string file_version = workbook.file_version_xml();

  const auto expect_loaded = [&](const Workbook& loaded) {
    ASSERT_EQ(loaded.sheet_count(), 1U);
    EXPECT_EQ(loaded.file_version_xml(), file_version);
    EXPECT_TRUE(loaded.calc_options().has_calc_id);
    EXPECT_EQ(loaded.calc_options().calc_id, kCurrentExcelCalcId);
    EXPECT_EQ(loaded.calc_features(), ExpectedCalcFeatures());
    EXPECT_FALSE(loaded.opens_with_recalc());
    const Cell* cell = loaded.sheet(0U).cell_at(0U, 0U);
    ASSERT_NE(cell, nullptr);
    ASSERT_TRUE(cell->cached_value.is_number());
    EXPECT_EQ(cell->cached_value.as_number(), 2.0);
  };

  const Bytes xlsx_first_save = SaveXlsx(workbook);
  Workbook xlsx_loaded = LoadXlsx(xlsx_first_save);
  expect_loaded(xlsx_loaded);
  const Bytes xlsx_second_save = SaveXlsx(xlsx_loaded);
  const std::string xlsx_first_xml = EntryText(xlsx_first_save, "xl/workbook.xml");
  const std::string xlsx_second_xml = EntryText(xlsx_second_save, "xl/workbook.xml");
  ExpectSameXlsxCalcProperties(xlsx_second_xml, xlsx_first_xml, __LINE__);

  const Bytes xlsb_first_save = SaveXlsb(workbook);
  Workbook xlsb_loaded = LoadXlsb(xlsb_first_save);
  expect_loaded(xlsb_loaded);
  const std::vector<RecordData> xlsb_first_records = WorkbookRecords(xlsb_first_save);
  const std::vector<RecordData> xlsb_second_records = WorkbookRecords(SaveXlsb(xlsb_loaded));
  EXPECT_EQ(Payloads(xlsb_second_records, kBrtFileVersion), Payloads(xlsb_first_records, kBrtFileVersion));
  EXPECT_EQ(Payloads(xlsb_second_records, kBrtCalcProp), Payloads(xlsb_first_records, kBrtCalcProp));
  ExpectSameRecords(CalcFeaturesBlock(xlsb_first_records), CalcFeaturesBlock(xlsb_second_records));
}

TEST(CalcFeaturesIo, ClearedItemsStayClearedThroughAReload) {
  Workbook workbook = Workbook::create();
  workbook.set_file_version_xml("");
  workbook.mutable_calc_options() = CalcOptions{};
  workbook.set_calc_features({});

  Workbook xlsx_loaded = LoadXlsx(SaveXlsx(workbook));
  EXPECT_TRUE(xlsx_loaded.file_version_xml().empty());
  EXPECT_FALSE(xlsx_loaded.calc_options().has_calc_id);
  EXPECT_TRUE(xlsx_loaded.calc_features().empty());
  const std::string xlsx_xml = EntryText(SaveXlsx(xlsx_loaded), "xl/workbook.xml");
  EXPECT_EQ(Element(xlsx_xml, "fileVersion"), "");
  EXPECT_EQ(Element(xlsx_xml, "calcPr"), "");
  EXPECT_EQ(ExtByUri(RootExtList(xlsx_xml), kCalcFeaturesUri), "");

  Workbook xlsb_loaded = LoadXlsb(SaveXlsb(workbook));
  EXPECT_FALSE(xlsb_loaded.calc_options().has_calc_id);
  EXPECT_TRUE(xlsb_loaded.calc_features().empty());
  EXPECT_EQ(xlsb_loaded.file_version_xml(),
            "<fileVersion appName=\"xl\" lastEdited=\"7\" lowestEdited=\"7\" rupBuild=\"10628\"/>");
  const std::vector<RecordData> xlsb_records = WorkbookRecords(SaveXlsb(xlsb_loaded));
  EXPECT_TRUE(Payloads(xlsb_records, kBrtCalcProp).empty());
  EXPECT_TRUE(Payloads(xlsb_records, kBeginCalcFeatures).empty());
  EXPECT_EQ(Payloads(xlsb_records, kBrtFileVersion), std::vector<Bytes>{ExpectedDefaultFileVersionPayload()});
}

TEST(CalcFeaturesIo, PartialItemsStayPartial) {
  Workbook xlsx_loaded = LoadXlsx(ReadFixture("excel/cf_x14_external_threshold/ext_cell_authored.xlsx"));
  EXPECT_TRUE(xlsx_loaded.file_version_xml().empty());
  EXPECT_TRUE(xlsx_loaded.calc_features().empty());
  EXPECT_TRUE(xlsx_loaded.calc_options().has_calc_id);
  EXPECT_EQ(xlsx_loaded.calc_options().calc_id, kCurrentExcelCalcId);
  const std::string xlsx_xml = EntryText(SaveXlsx(xlsx_loaded), "xl/workbook.xml");
  EXPECT_EQ(Element(xlsx_xml, "fileVersion"), "");
  EXPECT_EQ(Element(xlsx_xml, "calcPr"), "<calcPr calcId=\"191029\"/>");
  EXPECT_EQ(ExtByUri(RootExtList(xlsx_xml), kCalcFeaturesUri), "");

  Workbook xlsb_loaded = LoadXlsb(ReadFixture("excel/own_output/copy_sheet_pivot_refresh_M2.xlsb"));
  EXPECT_TRUE(xlsb_loaded.calc_features().empty());
  EXPECT_TRUE(xlsb_loaded.calc_options().has_calc_id);
  EXPECT_EQ(xlsb_loaded.calc_options().calc_id, 181029U);
  EXPECT_EQ(xlsb_loaded.file_version_xml(),
            "<fileVersion appName=\"xl\" lastEdited=\"7\" lowestEdited=\"7\" rupBuild=\"10628\"/>");
  const std::vector<RecordData> xlsb_records = WorkbookRecords(SaveXlsb(xlsb_loaded));
  EXPECT_TRUE(Payloads(xlsb_records, kBeginCalcFeatures).empty());
}

TEST(CalcFeaturesIo, BooksWithoutTheItemsStayWithout) {
  const Workbook xlsx_without = LoadXlsx(ReadFixture("excel/blankslot_authored.xlsx"));
  EXPECT_TRUE(xlsx_without.calc_features().empty());
  EXPECT_TRUE(xlsx_without.file_version_xml().empty());
  EXPECT_FALSE(xlsx_without.calc_options().has_calc_id);
  const std::string xlsx_without_saved = EntryText(SaveXlsx(xlsx_without), "xl/workbook.xml");
  EXPECT_EQ(Element(xlsx_without_saved, "fileVersion"), "");
  EXPECT_EQ(Element(xlsx_without_saved, "calcPr"), "");
  EXPECT_EQ(ExtByUri(RootExtList(xlsx_without_saved), kCalcFeaturesUri), "");
  const std::vector<RecordData> xlsx_without_records = WorkbookRecords(SaveXlsb(xlsx_without));
  EXPECT_EQ(Payloads(xlsx_without_records, kBeginCalcFeatures).size(), 0U);
  EXPECT_EQ(Payloads(xlsx_without_records, kBrtCalcProp).size(), 0U);
  EXPECT_EQ(Payloads(xlsx_without_records, kBrtFileVersion), std::vector<Bytes>{ExpectedDefaultFileVersionPayload()});

  const Workbook xlsb_without = LoadXlsb(ReadFixture("excel/own_output/copy_sheet_pivot_refresh_M2.xlsb"));
  const std::vector<RecordData> source_records =
      WorkbookRecords(ReadFixture("excel/own_output/copy_sheet_pivot_refresh_M2.xlsb"));
  EXPECT_TRUE(xlsb_without.calc_features().empty());
  EXPECT_EQ(Payloads(source_records, kBeginCalcFeatures).size(), 0U);
  const std::string xlsb_as_xlsx = EntryText(SaveXlsx(xlsb_without), "xl/workbook.xml");
  EXPECT_EQ(ExtByUri(RootExtList(xlsb_as_xlsx), kCalcFeaturesUri), "");
  EXPECT_EQ(Element(xlsb_as_xlsx, "calcPr").empty(), Payloads(source_records, kBrtCalcProp).empty());
  EXPECT_NE(Element(xlsb_as_xlsx, "fileVersion"), "");
}

TEST(CalcFeaturesIo, NonConformingXlsxExtIsKeptRawAndCountedOnXlsb) {
  const Bytes source = ReadFixture(kUdfCallsXlsx);
  const std::string workbook_xml = EntryText(source, "xl/workbook.xml");
  const std::string raw_ext = ExtByUri(RootExtList(workbook_xml), kCalcFeaturesUri);
  ASSERT_FALSE(raw_ext.empty());
  const auto baseline = xlsb::write_xlsb_with_result(LoadXlsx(source));
  ASSERT_TRUE(baseline);

  std::vector<std::pair<std::string, std::string>> variants;
  std::string extra_attribute = raw_ext;
  extra_attribute.insert(extra_attribute.find('>'), " vendor=\"x\"");
  variants.emplace_back("extra_attribute", std::move(extra_attribute));
  const std::size_t first_feature = raw_ext.find("<xcalcf:feature");
  const std::size_t first_feature_end =
      first_feature == std::string::npos ? std::string::npos : raw_ext.find("/>", first_feature);
  ASSERT_NE(first_feature_end, std::string::npos);
  std::string child = raw_ext;
  child.replace(first_feature_end, 2U, "><xcalcf:extra/></xcalcf:feature>");
  variants.emplace_back("unexpected_child", std::move(child));
  std::string foreign_namespace = ReplaceOnce(
      raw_ext, "http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures", "urn:other-calc-features");
  variants.emplace_back("foreign_namespace", std::move(foreign_namespace));
  std::string duplicate = workbook_xml;
  const std::size_t ext_end = duplicate.find("</extLst>");
  ASSERT_NE(ext_end, std::string::npos);
  duplicate.insert(ext_end, raw_ext);
  variants.emplace_back("duplicate_ext", std::move(duplicate));

  for (const auto& variant : variants) {
    SCOPED_TRACE(variant.first);
    const std::string changed_xml =
        variant.first == "duplicate_ext" ? variant.second : ReplaceOnce(workbook_xml, raw_ext, variant.second);
    const std::string expected_raw_ext_list = RootExtList(changed_xml);
    const Workbook workbook = LoadXlsx(RepackWorkbookXml(source, changed_xml));
    EXPECT_TRUE(workbook.calc_features().empty());
    const std::string saved_xml = EntryText(SaveXlsx(workbook), "xl/workbook.xml");
    EXPECT_EQ(RootExtList(saved_xml), expected_raw_ext_list);
    auto xlsb_saved = xlsb::write_xlsb_with_result(workbook);
    ASSERT_TRUE(static_cast<bool>(xlsb_saved)) << (xlsb_saved ? "" : xlsb_saved.error().message());
    EXPECT_EQ(Payloads(WorkbookRecords(xlsb_saved.value().bytes), kBeginCalcFeatures).size(), 0U);
    EXPECT_EQ(xlsb_saved.value().diagnostics.deferred_feature_count,
              baseline.value().diagnostics.deferred_feature_count + 1U);
  }
}

std::string CalcFeaturesExt(const std::vector<std::string>& names) {
  std::string ext = std::string("<ext uri=\"") + std::string(kCalcFeaturesUri) +
                    "\" xmlns:xcalcf=\"http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures\">"
                    "<xcalcf:calcFeatures>";
  for (const std::string& name : names) {
    ext += "<xcalcf:feature name=\"" + name + "\"/>";
  }
  return ext + "</xcalcf:calcFeatures></ext>";
}

std::vector<std::string> NumberedFeatureNames(std::size_t count) {
  std::vector<std::string> names;
  for (std::size_t i = 0; i < count; ++i) {
    names.push_back("microsoft.com:F" + std::to_string(i));
  }
  return names;
}

std::string FeatureNameOfBytes(std::size_t bytes) {
  const std::string prefix = "microsoft.com:";
  return prefix + std::string(bytes - prefix.size(), 'x');
}

std::string WorkbookXmlWithCalcFeatures(const std::string& workbook_xml, const std::vector<std::string>& names) {
  const std::string raw_ext = ExtByUri(RootExtList(workbook_xml), kCalcFeaturesUri);
  EXPECT_FALSE(raw_ext.empty());
  return ReplaceOnce(workbook_xml, raw_ext, CalcFeaturesExt(names));
}

TEST(CalcFeaturesIo, XlsxFeatureCountAndNameLengthAtCapAreModelled) {
  const Bytes source = ReadFixture(kUdfCallsXlsx);
  const std::string workbook_xml = EntryText(source, "xl/workbook.xml");
  const std::vector<std::vector<std::string>> cases = {NumberedFeatureNames(64U), {FeatureNameOfBytes(256U)}};
  for (const std::vector<std::string>& names : cases) {
    SCOPED_TRACE(names.size());
    const Workbook workbook = LoadXlsx(RepackWorkbookXml(source, WorkbookXmlWithCalcFeatures(workbook_xml, names)));
    EXPECT_EQ(workbook.calc_features(), names);
  }
}

TEST(CalcFeaturesIo, XlsxFeatureCountOrNameLengthOverCapIsKeptRaw) {
  const Bytes source = ReadFixture(kUdfCallsXlsx);
  const std::string workbook_xml = EntryText(source, "xl/workbook.xml");
  const std::vector<std::vector<std::string>> cases = {NumberedFeatureNames(65U), {FeatureNameOfBytes(257U)}};
  for (const std::vector<std::string>& names : cases) {
    SCOPED_TRACE(names.size());
    const std::string changed_xml = WorkbookXmlWithCalcFeatures(workbook_xml, names);
    const Workbook workbook = LoadXlsx(RepackWorkbookXml(source, changed_xml));
    EXPECT_TRUE(workbook.calc_features().empty());
    EXPECT_EQ(RootExtList(EntryText(SaveXlsx(workbook), "xl/workbook.xml")), RootExtList(changed_xml));
  }
}

TEST(CalcFeaturesIo, NonConformingXlsbBlockIsSkippedAndCounted) {
  const Bytes source = ReadFixture(kUdfCallsXlsb);
  const auto baseline = xlsb::read_xlsb(SpanOf(source));
  ASSERT_TRUE(static_cast<bool>(baseline)) << (baseline ? "" : baseline.error().message());
  const std::uint32_t baseline_skipped = baseline.value().skipped_feature_count;

  for (const std::string kind : {"bad_header", "unterminated", "duplicate", "empty", "too_many", "nul_name"}) {
    SCOPED_TRACE(kind);
    const Bytes malformed = RepackWorkbookRecords(source, MalformedCalcFeatures(source, kind));
    auto read = xlsb::read_xlsb(SpanOf(malformed));
    ASSERT_TRUE(static_cast<bool>(read)) << (read ? "" : read.error().message());
    EXPECT_TRUE(read.value().workbook.calc_features().empty());
    EXPECT_EQ(read.value().skipped_feature_count, baseline_skipped + 1U);
    const std::string saved_xml = EntryText(SaveXlsx(read.value().workbook), "xl/workbook.xml");
    EXPECT_EQ(ExtByUri(RootExtList(saved_xml), kCalcFeaturesUri), "");
    EXPECT_EQ(Payloads(WorkbookRecords(SaveXlsb(read.value().workbook)), kBeginCalcFeatures).size(), 0U);
  }
}

TEST(CalcFeaturesIo, CalcFeaturesWithoutCalcPropAreNotWrittenToXlsb) {
  Workbook workbook = Workbook::create();
  workbook.mutable_calc_options() = CalcOptions{};
  workbook.set_calc_features(ExpectedCalcFeatures());
  const auto saved = xlsb::write_xlsb_with_result(workbook);
  ASSERT_TRUE(static_cast<bool>(saved)) << (saved ? "" : saved.error().message());
  const std::vector<RecordData> records = WorkbookRecords(saved.value().bytes);
  EXPECT_EQ(Payloads(records, kBrtCalcProp).size(), 0U);
  EXPECT_EQ(Payloads(records, kBeginCalcFeatures).size(), 0U);
  EXPECT_EQ(saved.value().diagnostics.deferred_feature_count, 1U);
  const std::string xlsx_xml = EntryText(SaveXlsx(workbook), "xl/workbook.xml");
  EXPECT_NE(ExtByUri(RootExtList(xlsx_xml), kCalcFeaturesUri), "");
}

TEST(FileVersionIo, XlsxFileVersionDrivesTheXlsbRecord) {
  const Bytes source_xlsx = ReadFixture("excel/xlsb_parity/globals/bookview_extlst.xlsx");
  const Bytes source_xlsb = ReadFixture("excel/xlsb_parity/globals/bookview_extlst.xlsb");
  const Bytes saved = SaveXlsb(LoadXlsx(source_xlsx));
  EXPECT_EQ(Payloads(WorkbookRecords(saved), kBrtFileVersion), Payloads(WorkbookRecords(source_xlsb), kBrtFileVersion));
}

TEST(FileVersionIo, UnmappableFileVersionWritesTheConstantAndIsReported) {
  const std::vector<Bytes> constant{ExpectedDefaultFileVersionPayload()};

  const std::vector<std::string> invalid_xml = {
      "<fileVersion appName=\"xl\" lastEdited=\"7\" lowestEdited=\"7\" rupBuild=\"10628\" codeName=\"x\"/>",
      "<fileVersion appName=\"xl\" lastEdited=\"7\" lowestEdited=\"7\"/>",
      "<fileVersion appName=\"xl\" lastEdited=\"7\" lowestEdited=\"7\" rupBuild=\"" + std::string(65U, 'x') + "\"/>"};
  for (const std::string& xml : invalid_xml) {
    Workbook workbook = Workbook::create();
    workbook.set_file_version_xml(xml);
    const auto saved = xlsb::write_xlsb_with_result(workbook);
    ASSERT_TRUE(static_cast<bool>(saved)) << (saved ? "" : saved.error().message());
    EXPECT_EQ(Payloads(WorkbookRecords(saved.value().bytes), kBrtFileVersion), constant);
    EXPECT_EQ(saved.value().diagnostics.deferred_feature_count, 1U);
  }

  Workbook absent = Workbook::create();
  absent.set_file_version_xml("");
  const auto saved_absent = xlsb::write_xlsb_with_result(absent);
  ASSERT_TRUE(static_cast<bool>(saved_absent)) << (saved_absent ? "" : saved_absent.error().message());
  EXPECT_EQ(Payloads(WorkbookRecords(saved_absent.value().bytes), kBrtFileVersion), constant);
  EXPECT_EQ(saved_absent.value().diagnostics.deferred_feature_count, 0U);
}

void ExpectPatchedFileVersionIsSkippedAndCounted(bool lone_surrogate) {
  const Bytes source = ReadFixture(kUdfCallsXlsb);
  const auto baseline = xlsb::read_xlsb(SpanOf(source));
  ASSERT_TRUE(static_cast<bool>(baseline)) << (baseline ? "" : baseline.error().message());
  std::vector<RecordData> records = WorkbookRecords(source);
  bool patched = false;
  for (RecordData& record : records) {
    if (record.type != kBrtFileVersion) {
      continue;
    }
    if (lone_surrogate) {
      ASSERT_GE(record.payload.size(), 22U);
      // BrtFileVersion starts with the 16-byte GUID and the XLWideString length; make appName's first code unit lone.
      record.payload[20] = 0x00U;
      record.payload[21] = 0xD8U;
    } else {
      ASSERT_GE(record.payload.size(), 16U);
      record.payload[0] = 1U;
    }
    patched = true;
    break;
  }
  ASSERT_TRUE(patched);
  auto read = xlsb::read_xlsb(SpanOf(RepackWorkbookRecords(source, records)));
  ASSERT_TRUE(static_cast<bool>(read)) << (read ? "" : read.error().message());
  EXPECT_TRUE(read.value().workbook.file_version_xml().empty());
  EXPECT_EQ(read.value().skipped_feature_count, baseline.value().skipped_feature_count + 1U);
  EXPECT_EQ(Element(EntryText(SaveXlsx(read.value().workbook), "xl/workbook.xml"), "fileVersion"), "");
}

TEST(FileVersionIo, XlsbNonZeroGuidIsSkippedAndCounted) {
  ExpectPatchedFileVersionIsSkippedAndCounted(/*lone_surrogate=*/false);
}

TEST(FileVersionIo, XlsbLoneSurrogateStringIsSkippedAndCounted) {
  ExpectPatchedFileVersionIsSkippedAndCounted(/*lone_surrogate=*/true);
}

// An undecodable record is dropped from the load and counted once per record kind.
void ExpectPatchedRecordIsSkippedAndCounted(const Bytes& source, std::uint16_t type, bool append) {
  const auto baseline = xlsb::read_xlsb(SpanOf(source));
  ASSERT_TRUE(static_cast<bool>(baseline)) << (baseline ? "" : baseline.error().message());
  std::vector<RecordData> records = WorkbookRecords(source);
  std::size_t patched = 0;
  for (RecordData& record : records) {
    if (record.type != type) {
      continue;
    }
    if (append) {
      record.payload.push_back(0U);
    } else {
      record.payload.resize(4U);
    }
    ++patched;
  }
  ASSERT_GE(patched, 1U);
  if (patched == 1U) {
    // A second copy of the same undecodable record must not count again.
    const auto at =
        std::find_if(records.begin(), records.end(), [type](const RecordData& record) { return record.type == type; });
    const RecordData copy = *at;
    records.insert(at, copy);
  }
  auto read = xlsb::read_xlsb(SpanOf(RepackWorkbookRecords(source, records)));
  ASSERT_TRUE(static_cast<bool>(read)) << (read ? "" : read.error().message());
  EXPECT_EQ(read.value().skipped_feature_count, baseline.value().skipped_feature_count + 1U);
}

TEST(CalcPropIo, XlsbUndecodableCalcPropIsSkippedAndCounted) {
  ExpectPatchedRecordIsSkippedAndCounted(ReadFixture(kUdfCallsXlsb), kBrtCalcProp, /*append=*/false);
}

TEST(CalcPropIo, XlsbUndecodableBookViewIsSkippedAndCounted) {
  ExpectPatchedRecordIsSkippedAndCounted(ReadFixture(kUdfCallsXlsb), xlsb::kBrtBookView, /*append=*/false);
}

TEST(CalcPropIo, XlsbUndecodableBookProtectionIsSkippedAndCounted) {
  Workbook workbook = Workbook::create();
  workbook.set_workbook_protection_xml("<workbookProtection lockStructure=\"1\"/>");
  const Bytes source = SaveXlsb(workbook);
  ExpectPatchedRecordIsSkippedAndCounted(source, xlsb::kBrtBookProtection, /*append=*/true);
  std::vector<RecordData> records = WorkbookRecords(source);
  for (RecordData& record : records) {
    if (record.type == xlsb::kBrtBookProtection) {
      record.payload.push_back(0U);
    }
  }
  auto read = xlsb::read_xlsb(SpanOf(RepackWorkbookRecords(source, records)));
  ASSERT_TRUE(static_cast<bool>(read)) << (read ? "" : read.error().message());
  EXPECT_TRUE(read.value().workbook.workbook_protection_xml().empty());
}

// BrtCalcProp's iteration count is a u32 that Excel runs verbatim; none of these is folded into 1..32767.
TEST(CalcPropIo, XlsbIterationCountReadsBackVerbatim) {
  for (const std::uint32_t count : {0U, 1U, 32768U, 100000U, 4294967295U}) {
    Workbook workbook = Workbook::create();
    IterativeOptions opts;
    opts.enabled = true;
    opts.max_iterations = count;
    workbook.set_iterative_options(opts);
    const Workbook reloaded = LoadXlsb(SaveXlsb(workbook));
    EXPECT_TRUE(reloaded.iterative_options().enabled) << count;
    EXPECT_EQ(reloaded.iterative_options().max_iterations, count);
  }
}

// A calcPr without calcId saves calcId 0 in both formats, as Excel saves a bare one; an absent calcPr stays absent.
// Either way the book recalculates on its next open.
TEST(CalcPropIo, BareCalcPrSavesCalcIdZeroAndAbsentStaysAbsent) {
  const Bytes created = SaveXlsx(Workbook::create());
  const std::string xml = EntryText(created, "xl/workbook.xml");
  const std::string stamped = Element(xml, "calcPr");
  ASSERT_EQ(stamped, "<calcPr calcId=\"191029\"/>");
  for (const bool bare : {true, false}) {
    std::string edited = xml;
    edited.replace(edited.find(stamped), stamped.size(), bare ? "<calcPr/>" : "");
    const Workbook loaded = LoadXlsx(test::replace_part(SpanOf(created), "xl/workbook.xml", edited));
    EXPECT_EQ(loaded.calc_options().has_calc_id, bare);
    EXPECT_FALSE(loaded.keeps_cached_values_on_open()) << bare;
    const Bytes xlsx = SaveXlsx(loaded);
    EXPECT_EQ(Element(EntryText(xlsx, "xl/workbook.xml"), "calcPr"), bare ? "<calcPr calcId=\"0\"/>" : "") << bare;
    EXPECT_FALSE(LoadXlsx(xlsx).keeps_cached_values_on_open()) << bare;
    const std::vector<Bytes> calc_props = Payloads(WorkbookRecords(SaveXlsb(loaded)), kBrtCalcProp);
    ASSERT_EQ(calc_props.size(), bare ? 1U : 0U);
    if (bare) {
      ASSERT_GE(calc_props[0].size(), 4U);
      EXPECT_EQ(Bytes(calc_props[0].begin(), calc_props[0].begin() + 4), (Bytes{0U, 0U, 0U, 0U}));
    }
  }
}

TEST(XmlAttributeTextIsLossless, AcceptsValidTextWithoutControls) {
  EXPECT_TRUE(xml_attribute_text_is_lossless("microsoft.com:LET_WF"));
  EXPECT_TRUE(xml_attribute_text_is_lossless("a&b<c\"d>e'f"));
  EXPECT_TRUE(xml_attribute_text_is_lossless("\xE6\x97\xA5\xE6\x9C\xAC"));
  EXPECT_TRUE(xml_attribute_text_is_lossless("\xEF\xBF\xBD"));
  EXPECT_TRUE(xml_attribute_text_is_lossless("\xF0\x9F\xBF\xBF"));
}

TEST(XmlAttributeTextIsLossless, RejectsControlsNoncharactersAndInvalidUtf8) {
  EXPECT_FALSE(xml_attribute_text_is_lossless(std::string_view("a\0b", 3U)));
  EXPECT_FALSE(xml_attribute_text_is_lossless("a\x01"));
  EXPECT_FALSE(xml_attribute_text_is_lossless("a\tb"));
  EXPECT_FALSE(xml_attribute_text_is_lossless("a\nb"));
  EXPECT_FALSE(xml_attribute_text_is_lossless("a\rb"));
  EXPECT_FALSE(xml_attribute_text_is_lossless("a\xEF\xBF\xBE"));
  EXPECT_FALSE(xml_attribute_text_is_lossless("a\xEF\xBF\xBF"));
  // Lone surrogates arrive from UTF-16 decoding as three-byte encodings.
  EXPECT_FALSE(xml_attribute_text_is_lossless("a\xED\xA0\x80"));
  EXPECT_FALSE(xml_attribute_text_is_lossless("a\xED\xB0\x80"));
  EXPECT_FALSE(xml_attribute_text_is_lossless("a\xE6\x97"));
}

}  // namespace
}  // namespace io
}  // namespace formulon
