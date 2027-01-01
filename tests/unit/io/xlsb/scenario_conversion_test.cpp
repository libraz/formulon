//
// Scenarios across formats, against Mac Excel 365 xlsx/xlsb pairs of one book: the `<scenarios>` element and the
// BrtBeginScenMan block hold the same scenarios. The pairs cover scenario flags, comment and user;
// input-cell values and number formats; input-cell deleted / undone; the manager's absent current, show and
// sqref; several sqref ranges; several scenarios with mixed flags; non-ASCII text and a row past 65535.

#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_ids.h"
#include "io/xlsb/record_writer.h"
#include "io/xlsb/scenario_records.h"
#include "io/xlsb/tail_refs.h"
#include "io/xlsb/writer.h"
#include "sheet_metadata.h"
#include "sheet_passthrough.h"
#include "workbook.h"
#include "xlsb_twin_compare.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon::io::xlsb {
namespace {

namespace tc = test;

constexpr const char* kSheetBin = "xl/worksheets/sheet1.bin";
constexpr const char* kSheetXml = "xl/worksheets/sheet1.xml";

const char* const kBooks[] = {
    "excel/retained_children_edit/children_0_base",
    "excel/scenarios/scenario_flags",
    "excel/scenarios/input_values",
    "excel/scenarios/input_flags",
    "excel/scenarios/input_all_flags",
    "excel/scenarios/no_manager_attrs",
    "excel/scenarios/no_show_two_ranges",
    "excel/scenarios/current_without_sqref",
    "excel/scenarios/locked_and_hidden",
    "excel/scenarios/three_scenarios",
    "excel/scenarios/wide_values",
    "excel/scenarios/show_without_current",
};

std::string Fixture(const std::string& stem, const char* ext) {
  return std::string(FORMULON_FIXTURES_DIR) + "/" + stem + "." + ext;
}

/// The scenario block of `package`'s sheet, with the type of the record before it.
struct ScenarioBlock {
  std::uint16_t before = 0;
  std::vector<tc::IndexedRecord> records;
};

ScenarioBlock ScenariosOf(const tc::Bytes& package) {
  ScenarioBlock out;
  const std::optional<tc::Bytes> part = tc::ReadPart(package, kSheetBin);
  EXPECT_TRUE(part.has_value());
  if (!part) {
    return out;
  }
  const std::vector<tc::IndexedRecord> records = tc::SplitPart(*part);
  for (std::size_t i = 0; i < records.size(); ++i) {
    const std::uint16_t type = records[i].type;
    if (type < kBrtBeginScenMan || type > kBrtSlc) {
      continue;
    }
    if (out.records.empty() && i > 0U) {
      out.before = records[i - 1U].type;
    }
    out.records.push_back(records[i]);
  }
  return out;
}

/// The retained child of `wb`'s first sheet whose text starts with `open`; empty when it has none.
std::string RawChild(const Workbook& wb, std::string_view open) {
  for (const WorksheetRawChild& child : wb.sheet(0).raw_extensions()) {
    if (child.xml.compare(0, open.size(), open) == 0) {
      return child.xml;
    }
  }
  return {};
}

/// Saves `wb` as .xlsb, checks the deferred count, and reads the result back.
Workbook SaveAndReload(const Workbook& wb, std::uint32_t deferred) {
  auto written = write_xlsb_with_result(wb);
  EXPECT_TRUE(written.has_value());
  if (!written) {
    return Workbook::create();
  }
  EXPECT_EQ(written.value().diagnostics.deferred_feature_count, deferred);
  auto read = read_xlsb(ByteSpan{written.value().bytes.data(), written.value().bytes.size()});
  EXPECT_TRUE(read.has_value());
  return read ? std::move(read.value().workbook) : Workbook::create();
}

void ExpectSameBlock(const ScenarioBlock& ours, const ScenarioBlock& excel) {
  ASSERT_GE(excel.records.size(), 3U);
  ASSERT_EQ(ours.records.size(), excel.records.size());
  EXPECT_EQ(ours.before, excel.before);
  for (std::size_t i = 0; i < excel.records.size(); ++i) {
    EXPECT_EQ(ours.records[i].type, excel.records[i].type) << i;
    EXPECT_EQ(ours.records[i].payload, excel.records[i].payload) << i;
  }
}

/// The `<scenarios>` element of a sheet part's text; empty when it has none.
std::string ScenariosElement(const tc::Bytes& part) {
  const std::string text(part.begin(), part.end());
  const std::size_t from = text.find("<scenarios");
  const std::size_t to = text.find("</scenarios>");
  if (from == std::string::npos || to == std::string::npos) {
    return {};
  }
  return text.substr(from, to + std::string("</scenarios>").size() - from);
}

class XlsbScenarioConversion : public ::testing::TestWithParam<const char*> {};

TEST_P(XlsbScenarioConversion, XlsxElementWritesAsExcelsRecords) {
  const std::string stem = GetParam();
  const tc::Converted converted = tc::ConvertToXlsb(std::string(FORMULON_FIXTURES_DIR), stem + ".xlsx");
  ASSERT_TRUE(converted.error.empty()) << converted.error;
  ExpectSameBlock(ScenariosOf(converted.bytes), ScenariosOf(tc::ReadBytes(Fixture(stem, "xlsb"))));
}

TEST_P(XlsbScenarioConversion, XlsbRecordsWriteBackUnchanged) {
  const std::string stem = GetParam();
  const tc::Converted converted = tc::ConvertToXlsb(std::string(FORMULON_FIXTURES_DIR), stem + ".xlsb");
  ASSERT_TRUE(converted.error.empty()) << converted.error;
  ExpectSameBlock(ScenariosOf(converted.bytes), ScenariosOf(tc::ReadBytes(Fixture(stem, "xlsb"))));
}

TEST_P(XlsbScenarioConversion, XlsbRecordsSaveAsExcelsXlsxElement) {
  const std::string stem = GetParam();
  const tc::Bytes xlsb = tc::ReadBytes(Fixture(stem, "xlsb"));
  auto read = read_xlsb(ByteSpan{xlsb.data(), xlsb.size()});
  ASSERT_TRUE(read.has_value()) << read.error().message();
  auto written = write_ooxml(read.value().workbook);
  ASSERT_TRUE(written.has_value()) << written.error().message();
  const std::optional<tc::Bytes> ours = tc::ReadPart(written.value(), kSheetXml);
  const std::optional<tc::Bytes> excel = tc::ReadPart(tc::ReadBytes(Fixture(stem, "xlsx")), kSheetXml);
  ASSERT_TRUE(ours.has_value());
  ASSERT_TRUE(excel.has_value());
  const std::string excel_element = ScenariosElement(*excel);
  ASSERT_FALSE(excel_element.empty());
  EXPECT_EQ(ScenariosElement(*ours), excel_element);
}

INSTANTIATE_TEST_SUITE_P(ExcelPairs, XlsbScenarioConversion, ::testing::ValuesIn(kBooks));

// A row delete that takes one scenario's last input cell from a block kept as read clamps the manager's shown index
// to the scenarios left; an absent current index stays absent.
TEST(XlsbScenarioEdit, RetainedBlockKeepsAnAbsentCurrentWhenAScenarioIsDropped) {
  const std::vector<std::uint8_t> manager = {0xFF, 0xFF, 0x01, 0x00, 0xFF, 0xFF, 0xFF, 0xFF};
  const std::vector<std::uint8_t> scenario = {1, 0, 0,   0, 0,    0,    0,    0,    0, 0, 1, 0,
                                              0, 0, 's', 0, 0xFF, 0xFF, 0xFF, 0xFF, 0, 0, 0, 0};
  const auto cell = [](std::uint8_t row) {
    return std::vector<std::uint8_t>{row, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 0, 0, '1', 0};
  };
  XlsbSheetTail tail;
  emit_record(tail.before_merges, kBrtBeginScenMan, manager);
  for (const std::uint8_t row : {std::uint8_t{0}, std::uint8_t{4}}) {
    emit_record(tail.before_merges, kBrtBeginSct, scenario);
    emit_record(tail.before_merges, kBrtSlc, cell(row));
    emit_record(tail.before_merges, kBrtEndSct, std::vector<std::uint8_t>{});
  }
  emit_record(tail.before_merges, kBrtEndScenMan, std::vector<std::uint8_t>{});

  StructuralEdit edit;
  edit.index = 4;
  edit.count = 1;
  edit.is_delete = true;
  edit.row_axis = true;
  remap_tail_child_refs(tail, edit);

  const std::vector<FramedRecord> records = split_records(tail.before_merges);
  ASSERT_EQ(records.size(), 5U);
  ASSERT_EQ(records[0].type, kBrtBeginScenMan);
  ASSERT_GE(records[0].payload.size, 4U);
  EXPECT_EQ(records[0].payload.data[0], 0xFFU);  // current: absent
  EXPECT_EQ(records[0].payload.data[1], 0xFFU);
  EXPECT_EQ(records[0].payload.data[2], 0U);  // show: clamped to the one scenario left
  EXPECT_EQ(records[0].payload.data[3], 0U);
}

/// A one-scenario block whose single input cell carries `deleted` as its deleted flag field.
std::optional<std::string> DecodeWithDeletedFlag(std::uint8_t deleted) {
  const std::vector<std::uint8_t> manager = {0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF, 0xFF};
  const std::vector<std::uint8_t> scenario = {1, 0, 0,   0, 0,    0,    0,    0,    0, 0, 1, 0,
                                              0, 0, 's', 0, 0xFF, 0xFF, 0xFF, 0xFF, 0, 0, 0, 0};
  const std::vector<std::uint8_t> cell = {0, 0, 0, 0, 0, 0, 0, 0, deleted, 0, 0,   0,
                                          0, 0, 0, 0, 0, 0, 1, 0, 0,       0, '1', 0};
  const std::vector<XlsbRecord> records = {
      {kBrtBeginScenMan, ByteSpan{manager.data(), manager.size()}},
      {kBrtBeginSct, ByteSpan{scenario.data(), scenario.size()}},
      {kBrtSlc, ByteSpan{cell.data(), cell.size()}},
      {kBrtEndSct, ByteSpan{nullptr, 0U}},
  };
  return decode_scenarios(records);
}

TEST(XlsbScenarioRecords, InputCellFlagReadsOnlyZeroOrOne) {
  const std::optional<std::string> kept = DecodeWithDeletedFlag(0U);
  ASSERT_TRUE(kept.has_value());
  EXPECT_EQ(kept->find("deleted"), std::string::npos);
  const std::optional<std::string> deleted = DecodeWithDeletedFlag(1U);
  ASSERT_TRUE(deleted.has_value());
  EXPECT_NE(deleted->find("deleted=\"1\""), std::string::npos);
  EXPECT_FALSE(DecodeWithDeletedFlag(2U).has_value());
}

// A `<scenarios>` element writes as a block and reads back, or every one of its scenarios counts as deferred when part
// of it falls outside the records; a child that does not parse counts as one.
TEST(XlsbScenarioLoss, EveryScenarioIsWrittenOrCountedAsDeferred) {
  const tc::Bytes xlsx = tc::ReadBytes(Fixture("excel/scenarios/three_scenarios", "xlsx"));
  auto read = read_ooxml(ByteSpan{xlsx.data(), xlsx.size()});
  ASSERT_TRUE(read.has_value()) << read.error().message();
  Workbook& wb = read.value().workbook;
  const std::string element = RawChild(wb, "<scenarios");
  ASSERT_FALSE(element.empty());
  std::uint32_t scenarios = 0U;
  for (std::size_t at = element.find("<scenario "); at != std::string::npos; at = element.find("<scenario ", at + 1U)) {
    ++scenarios;
  }
  ASSERT_EQ(scenarios, 3U);
  auto plain = write_xlsb_with_result(wb);
  ASSERT_TRUE(plain.has_value());
  const std::uint32_t base = plain.value().diagnostics.deferred_feature_count;
  EXPECT_EQ(RawChild(SaveAndReload(wb, base), "<scenarios"), element);

  write_scenarios(wb.sheet(0).mutable_raw_extensions(), "<scenarios unknownAttr=\"1\"" + element.substr(10U));
  EXPECT_EQ(RawChild(SaveAndReload(wb, base + scenarios), "<scenarios"), "");

  write_scenarios(wb.sheet(0).mutable_raw_extensions(), "<scenarios><scenario name=\"a\">");
  EXPECT_EQ(RawChild(SaveAndReload(wb, base + 1U), "<scenarios"), "");
}

// A kept child whose name only begins with `scenarios` is not the scenario manager: the save writes no block for it,
// and replacing the scenarios leaves it in place.
TEST(XlsbScenarioEdit, KeptChildNamedAfterScenariosIsNotTheManager) {
  Workbook wb = Workbook::create();
  const std::string kept = "<scenariosExt/>";
  wb.sheet(0).mutable_raw_extensions().push_back(
      WorksheetRawChild{static_cast<std::uint32_t>(worksheet_child::slot_of("scenarios")), kept});
  auto written = write_xlsb_with_result(wb);
  ASSERT_TRUE(written.has_value());
  EXPECT_TRUE(ScenariosOf(tc::Bytes(written.value().bytes.begin(), written.value().bytes.end())).records.empty());

  WorksheetRawExtensions& raw = wb.sheet(0).mutable_raw_extensions();
  write_scenarios(raw, "");
  ASSERT_EQ(raw.size(), 1U);
  EXPECT_EQ(raw[0].xml, kept);
}

}  // namespace
}  // namespace formulon::io::xlsb
