// PtgList flag bits against the Excel-written workbooks under tests/fixtures/excel: the writer may set only bits
// some Excel-written PtgList carries, the reader accepts a PtgList whose unused bit is set, and an explicit `#Data`
// keeps the row type Excel stores for it. A lone column decodes to a payload that reads back as that column.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <cstdio>
#include <filesystem>
#include <map>
#include <string>
#include <vector>

#include "cell.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/ptg_list.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/record.h"
#include "io/xlsb/writer.h"
#include "io/zip_reader.h"
#include "parser/ast.h"
#include "parser/structured_ref_payload.h"
#include "table.h"
#include "utils/arena.h"
#include "workbook.h"
#include "writer_test_helpers.h"
#include "zip_repack_helpers.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon {
namespace io {
namespace xlsb {
namespace {

constexpr std::size_t kFlagsAt = 4;  // ptg, eptg, ixti
constexpr std::size_t kPtgListSize = 14;
constexpr std::uint16_t kUnusedBit = 0x0200;
constexpr std::uint16_t kBrtFmlaString = 8;
constexpr std::uint16_t kBrtFmlaNum = 9;
constexpr std::uint16_t kBrtFmlaBool = 10;
constexpr std::uint16_t kBrtFmlaError = 11;
constexpr std::uint16_t kBrtListCCFmla = 351;

std::vector<std::uint8_t> ReadFile(const std::string& path) {
  std::vector<std::uint8_t> out;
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

std::string Fixture(const std::string& relative) {
  return std::string(FORMULON_FIXTURES_DIR) + "/excel/" + relative;
}

std::uint32_t U32At(const std::uint8_t* p) {
  return static_cast<std::uint32_t>(p[0]) | (static_cast<std::uint32_t>(p[1]) << 8U) |
         (static_cast<std::uint32_t>(p[2]) << 16U) | (static_cast<std::uint32_t>(p[3]) << 24U);
}

/// Offset of `cce` in a formula record's payload; npos for a record that holds no formula.
std::size_t CceOffset(const FramedRecord& rec) {
  constexpr std::size_t kCell = 8;
  switch (rec.type) {
    case kBrtFmlaNum:
      return kCell + 8U + 2U;
    case kBrtFmlaBool:
    case kBrtFmlaError:
      return kCell + 1U + 2U;
    case kBrtFmlaString:
      return rec.payload.size >= kCell + 4U ? kCell + 4U + 2U * U32At(rec.payload.data + kCell) + 2U
                                            : std::string::npos;
    case kBrtListCCFmla:
      return 1U;
    default:
      return std::string::npos;
  }
}

/// Every PtgList in the cell and calculated-column formulas of `part`, as the payload offset of its first byte.
std::vector<std::size_t> PtgListOffsets(const std::vector<std::uint8_t>& part) {
  std::vector<std::size_t> out;
  for (const FramedRecord& rec : split_records(part)) {
    const std::size_t cce_at = CceOffset(rec);
    if (cce_at == std::string::npos || cce_at + 4U > rec.payload.size) {
      continue;
    }
    const std::size_t begin = cce_at + 4U;
    const std::size_t end = std::min<std::size_t>(rec.payload.size, begin + U32At(rec.payload.data + cce_at));
    const std::size_t base = static_cast<std::size_t>(rec.payload.data - part.data());
    for (std::size_t i = begin; i + kFlagsAt + 2U <= end; ++i) {
      if (rec.payload.data[i] == kPtgList && rec.payload.data[i + 1U] == kEptgList) {
        out.push_back(base + i);
      }
    }
  }
  return out;
}

std::uint16_t FlagsAt(const std::vector<std::uint8_t>& part, std::size_t ptg) {
  return static_cast<std::uint16_t>(part[ptg + kFlagsAt] | (part[ptg + kFlagsAt + 1U] << 8U));
}

/// The PtgList flags of every `.bin` part of `package`.
std::vector<std::uint16_t> PtgListFlags(const std::vector<std::uint8_t>& package) {
  std::vector<std::uint16_t> out;
  ZipReader zip;
  if (!zip.open(SpanOf(package))) {
    return out;
  }
  for (const std::string& name : zip.list_entries()) {
    if (name.size() < 4U || name.compare(name.size() - 4U, 4U, ".bin") != 0) {
      continue;
    }
    auto bytes = zip.read_entry(name);
    if (!bytes) {
      continue;
    }
    for (const std::size_t ptg : PtgListOffsets(bytes.value())) {
      out.push_back(FlagsAt(bytes.value(), ptg));
    }
  }
  return out;
}

std::vector<std::uint8_t> WriteXlsb(const Workbook& wb) {
  auto result = write_xlsb_with_result(wb);
  EXPECT_TRUE(static_cast<bool>(result)) << (result ? "" : result.error().message());
  return result ? std::move(result.value().bytes) : std::vector<std::uint8_t>{};
}

TEST(XlsbPtgListFlags, WriterSetsOnlyBitsExcelWrites) {
  std::uint16_t excel_bits = 0;
  std::size_t excel_lists = 0;
  std::size_t written_lists = 0;
  std::vector<std::uint16_t> written;
  for (const auto& entry : std::filesystem::recursive_directory_iterator(Fixture(""))) {
    if (entry.path().extension() != ".xlsb") {
      continue;
    }
    const std::vector<std::uint8_t> bytes = ReadFile(entry.path().string());
    const std::vector<std::uint16_t> flags = PtgListFlags(bytes);
    for (const std::uint16_t f : flags) {
      excel_bits |= f;
    }
    excel_lists += flags.size();
    if (flags.empty()) {
      continue;
    }
    auto loaded = read_xlsb(SpanOf(bytes));
    ASSERT_TRUE(static_cast<bool>(loaded)) << entry.path();
    const std::vector<std::uint16_t> ours = PtgListFlags(WriteXlsb(loaded.value().workbook));
    written.insert(written.end(), ours.begin(), ours.end());
  }
  const std::vector<std::uint8_t> xlsx = ReadFile(Fixture("table_totals/base.xlsx"));
  auto from_xlsx = read_ooxml(SpanOf(xlsx));
  ASSERT_TRUE(static_cast<bool>(from_xlsx));
  const std::vector<std::uint16_t> converted = PtgListFlags(WriteXlsb(from_xlsx.value().workbook));
  written.insert(written.end(), converted.begin(), converted.end());
  written_lists = written.size();
  ASSERT_GT(excel_lists, 0U);
  ASSERT_GT(written_lists, 0U);
  for (const std::uint16_t f : written) {
    EXPECT_EQ(f & static_cast<std::uint16_t>(~excel_bits), 0U) << std::hex << "flags 0x" << f;
  }
}

TEST(XlsbPtgListFlags, TotalsRowReferenceConvertsToExcelFlags) {
  const std::vector<std::uint8_t> xlsx = ReadFile(Fixture("table_totals/base.xlsx"));
  auto from_xlsx = read_ooxml(SpanOf(xlsx));
  ASSERT_TRUE(static_cast<bool>(from_xlsx));
  const std::vector<std::uint16_t> ours = PtgListFlags(WriteXlsb(from_xlsx.value().workbook));
  const std::vector<std::uint16_t> excel = PtgListFlags(ReadFile(Fixture("table_totals/base_excel.xlsb")));
  ASSERT_EQ(excel.size(), 2U);
  EXPECT_EQ(ours, excel);
}

TEST(XlsbPtgListFlags, ReaderAcceptsTheUnusedBit) {
  const std::vector<std::uint8_t> package = ReadFile(Fixture("table_totals/base_excel.xlsb"));
  std::map<std::string, std::vector<std::uint8_t>> patched;
  for (const char* name : {"xl/worksheets/sheet4.bin", "xl/worksheets/sheet5.bin"}) {
    ZipReader zip;
    ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(package))));
    auto part = zip.read_entry(name);
    ASSERT_TRUE(static_cast<bool>(part)) << name;
    std::vector<std::uint8_t> bytes = std::move(part.value());
    const std::vector<std::size_t> lists = PtgListOffsets(bytes);
    ASSERT_EQ(lists.size(), 1U) << name;
    bytes[lists[0] + kFlagsAt + 1U] |= static_cast<std::uint8_t>(kUnusedBit >> 8U);
    patched.emplace(name, std::move(bytes));
  }
  auto plain = read_xlsb(SpanOf(package));
  const std::vector<std::uint8_t> repacked = RepackWithEntries(package, patched);
  auto with_bit = read_xlsb(SpanOf(repacked));
  ASSERT_TRUE(static_cast<bool>(plain));
  ASSERT_TRUE(static_cast<bool>(with_bit));
  for (const std::size_t sheet : {3U, 4U}) {
    const Cell* expected = plain.value().workbook.sheet(sheet).cell_at(4, 2);
    const Cell* actual = with_bit.value().workbook.sheet(sheet).cell_at(4, 2);
    ASSERT_NE(expected, nullptr);
    ASSERT_NE(actual, nullptr);
    EXPECT_EQ(actual->formula_text, expected->formula_text);
    EXPECT_NE(actual->formula_text.find("[h3]"), std::string::npos) << actual->formula_text;
  }
}

/// The 14-byte PtgList tokens of `.bin` part `name` of `package`, in record order.
std::vector<std::vector<std::uint8_t>> PtgListTokens(const std::vector<std::uint8_t>& package,
                                                     const std::string& name) {
  std::vector<std::vector<std::uint8_t>> out;
  ZipReader zip;
  if (!zip.open(SpanOf(package))) {
    return out;
  }
  auto part = zip.read_entry(name);
  if (!part) {
    return out;
  }
  const std::vector<std::uint8_t>& bytes = part.value();
  for (const std::size_t ptg : PtgListOffsets(bytes)) {
    if (ptg + kPtgListSize <= bytes.size()) {
      out.emplace_back(bytes.begin() + static_cast<std::ptrdiff_t>(ptg),
                       bytes.begin() + static_cast<std::ptrdiff_t>(ptg + kPtgListSize));
    }
  }
  return out;
}

// Excel's PtgList token cut at every length refuses as truncated on both decoders; the whole token is consumed.
TEST(XlsbPtgListFlags, ACutTokenIsTruncatedAndAWholeOneIsConsumed) {
  const std::vector<std::vector<std::uint8_t>> excel =
      PtgListTokens(ReadFile(Fixture("table_data_specifier.xlsb")), "xl/worksheets/sheet1.bin");
  ASSERT_FALSE(excel.empty());
  const std::vector<std::uint8_t>& token = excel.front();
  for (std::size_t size = 0; size <= token.size(); ++size) {
    SCOPED_TRACE(size);
    Arena arena;
    ByteSpan cursor{token.data(), size};
    auto local = decode_ptg_list(cursor, arena, nullptr);
    ByteSpan external_cursor{token.data(), size};
    ByteSpan extra{};
    auto external = decode_external_ptg_list(external_cursor, extra, 1U, arena);
    ASSERT_FALSE(static_cast<bool>(local));
    ASSERT_FALSE(static_cast<bool>(external));
    if (size == token.size()) {
      EXPECT_EQ(local.error().code, FormulonErrorCode::kIoXlsbUnsupportedPtg);
      EXPECT_EQ(cursor.size, 0U);
      EXPECT_EQ(external_cursor.size, 0U);
      continue;
    }
    EXPECT_EQ(local.error().code, FormulonErrorCode::kIoXlsbRecordTruncated);
    EXPECT_EQ(local.error().message(), "PtgList payload truncated");
    EXPECT_EQ(external.error().code, FormulonErrorCode::kIoXlsbRecordTruncated);
    EXPECT_EQ(external.error().message(), "PtgList payload truncated");
  }
}

// Excel stores `Table1[#Data]` as row type 4 (B2:B4 of the fixture hold `=ROWS(Table1[#Data])`): the specifier
// survives the read, the xlsx text and the xlsb save, and an entered `#Data` saves as the same token.
TEST(XlsbPtgListFlags, ExplicitDataSpecifierKeepsExcelRowType) {
  const std::vector<std::uint8_t> package = ReadFile(Fixture("table_data_specifier.xlsb"));
  const std::vector<std::vector<std::uint8_t>> excel = PtgListTokens(package, "xl/worksheets/sheet1.bin");
  ASSERT_EQ(excel.size(), 3U);
  auto loaded = read_xlsb(SpanOf(package));
  ASSERT_TRUE(static_cast<bool>(loaded));
  Workbook& wb = loaded.value().workbook;
  for (std::uint32_t row = 1; row <= 3U; ++row) {
    const Cell* cell = wb.sheet(0).cell_at(row, 1);
    ASSERT_NE(cell, nullptr);
    EXPECT_EQ(cell->formula_text, "=ROWS(Table1[#Data])");
  }

  auto xlsx = write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(xlsx));
  ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(xlsx.value()))));
  auto sheet_xml = zip.read_entry("xl/worksheets/sheet1.xml");
  ASSERT_TRUE(static_cast<bool>(sheet_xml));
  const std::string xml(sheet_xml.value().begin(), sheet_xml.value().end());
  EXPECT_NE(xml.find("<f>ROWS(Table1[#Data])</f>"), std::string::npos) << xml;
  EXPECT_EQ(xml.find("Table1[]"), std::string::npos) << xml;

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 4, 1, "=ROWS(Table1[#Data])")));
  const std::vector<std::vector<std::uint8_t>> ours = PtgListTokens(WriteXlsb(wb), "xl/worksheets/sheet1.bin");
  ASSERT_EQ(ours.size(), 4U);
  for (std::size_t i = 0; i < excel.size(); ++i) {
    EXPECT_EQ(ours[i], excel[i]) << "token " << i;
  }
  EXPECT_EQ(ours[3], excel[0]);
}

// Excel stores `#Data` with a column as row type 4 as well (D4 of the fixture holds `=SUM(TblA[[#Data],[Col1]])`;
// D1:D6 hold every table-reference shape): the read keeps the specifier and the save writes Excel's tokens.
TEST(XlsbPtgListFlags, DataSpecifierWithColumnKeepsExcelRowType) {
  const std::vector<std::uint8_t> package = ReadFile(Fixture("table_data_column_specifier.xlsb"));
  const std::vector<std::vector<std::uint8_t>> excel = PtgListTokens(package, "xl/worksheets/sheet1.bin");
  ASSERT_EQ(excel.size(), 6U);
  auto loaded = read_xlsb(SpanOf(package));
  ASSERT_TRUE(static_cast<bool>(loaded));
  Workbook& wb = loaded.value().workbook;
  const Cell* d4 = wb.sheet(0).cell_at(3, 3);
  ASSERT_NE(d4, nullptr);
  EXPECT_EQ(d4->formula_text, "=SUM(TblA[[#Data],[Col1]])");
  const Cell* d1 = wb.sheet(0).cell_at(0, 3);
  ASSERT_NE(d1, nullptr);
  EXPECT_EQ(d1->formula_text, "=SUM(TblA[Col1])");

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 6, 3, "=SUM(TblA[[#Data],[Col1]])")));
  const std::vector<std::vector<std::uint8_t>> ours = PtgListTokens(WriteXlsb(wb), "xl/worksheets/sheet1.bin");
  ASSERT_EQ(ours.size(), 7U);
  for (std::size_t i = 0; i < excel.size(); ++i) {
    EXPECT_EQ(ours[i], excel[i]) << "token " << i;
  }
  EXPECT_EQ(ours[6], excel[3]);
}

// A column whose name starts with `@` or has a space at an edge keeps its brackets, so the payload names that column
// rather than this row of another one or a trimmed name.
TEST(XlsbPtgListFlags, LoneColumnPayloadReadsBackAsThatColumn) {
  std::vector<TableMetadata> tables(1);
  tables[0].id = 1U;
  tables[0].display_name = "Tbl";
  for (const char* name : {"Plain", "@x", " Amt", "Amt ", "a'b"}) {
    TableColumn column;
    column.name = name;
    tables[0].columns.push_back(column);
  }
  for (std::uint16_t col = 0; col < tables[0].columns.size(); ++col) {
    const std::string& name = tables[0].columns[col].name;
    SCOPED_TRACE(name);
    // ptg, eptg, ixti, flags (one column, data rows), listIndex, colFirst, colLast.
    const std::uint8_t token[kPtgListSize] = {kPtgList,
                                              kEptgList,
                                              0,
                                              0,
                                              0x01,
                                              0x00,
                                              0x01,
                                              0,
                                              0,
                                              0,
                                              static_cast<std::uint8_t>(col),
                                              0,
                                              static_cast<std::uint8_t>(col),
                                              0};
    ByteSpan cursor{token, sizeof(token)};
    Arena arena;
    auto node = decode_ptg_list(cursor, arena, &tables);
    ASSERT_TRUE(static_cast<bool>(node)) << node.error().message();
    const auto payload = parser::parse_structured_ref_payload_text(node.value()->as_structured_ref_column());
    ASSERT_TRUE(payload.has_value());
    EXPECT_EQ(payload->specifiers, 0U);
    EXPECT_EQ(payload->columns, std::vector<std::string>{name});
  }
}

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
