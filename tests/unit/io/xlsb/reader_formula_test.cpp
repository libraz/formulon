// In-memory XLSB reader tests grouped by cells, formulas, validation, and passthrough.

#include <algorithm>
#include <array>
#include <cstdint>
#include <cstring>
#include <limits>
#include <string>
#include <string_view>
#include <vector>

#include "cell.h"
#include "defined_name.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "gtest/gtest.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/writer.h"
#include "io/zip_reader.h"
#include "miniz.h"
#include "reader_test_helpers.h"
#include "sheet.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {
using namespace reader_test_support;
TEST(XlsbReader, DecodesFormulaAndPreservesCachedValue) {
  // rgce = `PtgInt 5` (`=5`): 0x1E 0x05 0x00.
  const std::vector<std::uint8_t> rgce = {0x1E, 0x05, 0x00};
  std::vector<PartFile> parts;
  parts.push_back({"[Content_Types].xml", StringToBytes(ContentTypesXml())});
  parts.push_back({"_rels/.rels", StringToBytes(PackageRelsXml())});
  parts.push_back({"xl/_rels/workbook.bin.rels", StringToBytes(WorkbookRelsXml())});
  parts.push_back({"xl/workbook.bin", WorkbookBin()});
  parts.push_back({"xl/worksheets/sheet1.bin", SheetBinFmlaNum(5.0, rgce)});
  parts.push_back({"xl/worksheets/sheet2.bin", SheetBinReal(1.0)});

  const std::vector<std::uint8_t> archive = BuildZip(parts);
  auto result = read_xlsb(SpanOf(archive));
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message() << " | " << result.error().context();

  const Cell* c = result.value().workbook.sheet(0).cell_at(0, 0);
  ASSERT_NE(c, nullptr);
  // The real formula text is decoded from the Ptg stream.
  EXPECT_EQ(c->formula_text, "=5");
  // The cached value is preserved.
  ASSERT_TRUE(c->cached_value.is_number());
  EXPECT_EQ(c->cached_value.as_number(), 5.0);
}
TEST(XlsbReader, UndecodableFormulaPreservesCachedValueWithoutFakeFormula) {
  // rgce = `PtgName` (0x23) + a 4-byte name index. PtgName is not in the
  // supported common-token set, so the decode fails and the reader must
  // preserve the cached value and store NO formula (never a fake one
  // that would recalc to #NAME?).
  const std::vector<std::uint8_t> rgce = {0x23, 0x01, 0x00, 0x00, 0x00};
  std::vector<PartFile> parts;
  parts.push_back({"[Content_Types].xml", StringToBytes(ContentTypesXml())});
  parts.push_back({"_rels/.rels", StringToBytes(PackageRelsXml())});
  parts.push_back({"xl/_rels/workbook.bin.rels", StringToBytes(WorkbookRelsXml())});
  parts.push_back({"xl/workbook.bin", WorkbookBin()});
  parts.push_back({"xl/worksheets/sheet1.bin", SheetBinFmlaNum(42.0, rgce)});
  parts.push_back({"xl/worksheets/sheet2.bin", SheetBinReal(1.0)});

  const std::vector<std::uint8_t> archive = BuildZip(parts);
  auto result = read_xlsb(SpanOf(archive));
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message() << " | " << result.error().context();

  const Cell* c = result.value().workbook.sheet(0).cell_at(0, 0);
  ASSERT_NE(c, nullptr);
  // No fabricated formula.
  EXPECT_TRUE(c->formula_text.empty());
  // Cached value preserved so the cell still shows the right number.
  ASSERT_TRUE(c->cached_value.is_number());
  EXPECT_EQ(c->cached_value.as_number(), 42.0);
  EXPECT_EQ(result.value().undecoded_formula_count, 1U);
  EXPECT_EQ(result.value().undecoded_defined_name_count, 0U);
}
TEST(XlsbReader, ExternalBookNameInCellFormulaKeepsCachedValueAndCounts) {
  // rgce = `PtgNameX` (0x39) + ixti (u16) + name index (u32): a defined
  // name owned by another workbook. Resolving it needs the supporting-
  // book and external-name tables, which this reader does not decode, so
  // the token stays explicitly unsupported. Reusing the index against
  // this workbook's own name table would silently retarget the formula
  // at a different name, so the cell must instead fall back to the same
  // contract an undecodable stream gets: cached value kept, no formula,
  // one diagnostic counted.
  const std::vector<std::uint8_t> rgce = {0x39, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00};
  std::vector<PartFile> parts;
  parts.push_back({"[Content_Types].xml", StringToBytes(ContentTypesXml())});
  parts.push_back({"_rels/.rels", StringToBytes(PackageRelsXml())});
  parts.push_back({"xl/_rels/workbook.bin.rels", StringToBytes(WorkbookRelsXml())});
  parts.push_back({"xl/workbook.bin", WorkbookBin()});
  parts.push_back({"xl/worksheets/sheet1.bin", SheetBinFmlaNum(7.25, rgce)});
  parts.push_back({"xl/worksheets/sheet2.bin", SheetBinReal(1.0)});

  const std::vector<std::uint8_t> archive = BuildZip(parts);
  auto result = read_xlsb(SpanOf(archive));
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message() << " | " << result.error().context();

  const Cell* c = result.value().workbook.sheet(0).cell_at(0, 0);
  ASSERT_NE(c, nullptr);
  EXPECT_TRUE(c->formula_text.empty());
  ASSERT_TRUE(c->cached_value.is_number());
  EXPECT_EQ(c->cached_value.as_number(), 7.25);
  EXPECT_EQ(result.value().undecoded_formula_count, 1U);
  EXPECT_EQ(result.value().undecoded_defined_name_count, 0U);
}
TEST(XlsbReader, DecodableDefinedNameRegistersAndCountsNothing) {
  // Positive control for the record builder the next test relies on: a
  // `BrtName` whose rgce is `PtgInt 5` must reach the workbook intact,
  // so a zero counter there means "nothing was undecodable" rather than
  // "no name record was ever parsed".
  const std::vector<std::uint8_t> rgce = {0x1E, 0x05, 0x00};
  std::vector<PartFile> parts;
  parts.push_back({"[Content_Types].xml", StringToBytes(ContentTypesXml())});
  parts.push_back({"_rels/.rels", StringToBytes(PackageRelsXml())});
  parts.push_back({"xl/_rels/workbook.bin.rels", StringToBytes(WorkbookRelsXml())});
  parts.push_back({"xl/workbook.bin", WorkbookBin({NameRecord("Rate", rgce)})});
  parts.push_back({"xl/worksheets/sheet1.bin", SheetBinReal(1.0)});
  parts.push_back({"xl/worksheets/sheet2.bin", SheetBinReal(1.0)});

  const std::vector<std::uint8_t> archive = BuildZip(parts);
  auto result = read_xlsb(SpanOf(archive));
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message() << " | " << result.error().context();

  const std::vector<DefinedName>& names = result.value().workbook.defined_names();
  ASSERT_EQ(names.size(), 1U);
  EXPECT_EQ(names[0].name, "Rate");
  EXPECT_EQ(names[0].formula, "5");
  EXPECT_EQ(names[0].local_sheet_id, -1);
  EXPECT_EQ(result.value().undecoded_defined_name_count, 0U);
}
TEST(XlsbReader, StoragePlaceholderPrefixesAreCaseInsensitive) {
  const std::vector<std::uint8_t> rgce = {0x1E, 0x05, 0x00};
  std::vector<PartFile> parts;
  parts.push_back({"[Content_Types].xml", StringToBytes(ContentTypesXml())});
  parts.push_back({"_rels/.rels", StringToBytes(PackageRelsXml())});
  parts.push_back({"xl/_rels/workbook.bin.rels", StringToBytes(WorkbookRelsXml())});
  parts.push_back(
      {"xl/workbook.bin", WorkbookBin({NameRecord("_XlFn.Future", rgce), NameRecord("_XlPm.Parameter", rgce),
                                       NameRecord("_XlEtA.Function", rgce), NameRecord("Visible", rgce)})});
  parts.push_back({"xl/worksheets/sheet1.bin", SheetBinReal(1.0)});
  parts.push_back({"xl/worksheets/sheet2.bin", SheetBinReal(1.0)});

  const std::vector<std::uint8_t> archive = BuildZip(parts);
  auto result = read_xlsb(SpanOf(archive));
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message() << " | " << result.error().context();

  const std::vector<DefinedName>& names = result.value().workbook.defined_names();
  ASSERT_EQ(names.size(), 1U);
  EXPECT_EQ(names[0].name, "Visible");
  EXPECT_EQ(result.value().undecoded_defined_name_count, 0U);
}
TEST(XlsbReader, DefinedNameCommentSurvivesDecode) {
  // The Name Manager comment is the trailing `BrtName` string after
  // `rgce`/`rgcb`; a reader that stops at the formula body (or
  // misreads `cb`) never reaches it.
  const std::vector<std::uint8_t> rgce = {0x1E, 0x05, 0x00};
  std::vector<PartFile> parts;
  parts.push_back({"[Content_Types].xml", StringToBytes(ContentTypesXml())});
  parts.push_back({"_rels/.rels", StringToBytes(PackageRelsXml())});
  parts.push_back({"xl/_rels/workbook.bin.rels", StringToBytes(WorkbookRelsXml())});
  parts.push_back({"xl/workbook.bin", WorkbookBin({NameRecord("Rate", rgce, "The annual interest rate")})});
  parts.push_back({"xl/worksheets/sheet1.bin", SheetBinReal(1.0)});
  parts.push_back({"xl/worksheets/sheet2.bin", SheetBinReal(1.0)});

  const std::vector<std::uint8_t> archive = BuildZip(parts);
  auto result = read_xlsb(SpanOf(archive));
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message() << " | " << result.error().context();

  const std::vector<DefinedName>& names = result.value().workbook.defined_names();
  ASSERT_EQ(names.size(), 1U);
  EXPECT_EQ(names[0].comment, "The annual interest rate");
}
TEST(XlsbReader, ExternalBookNameInDefinedNameIsSkippedAndCounted) {
  // Same unsupported token, this time as a defined name's own body. The
  // name is dropped rather than registered with a fabricated formula,
  // and the read still succeeds so one external reference cannot cost
  // the caller the whole workbook.
  const std::vector<std::uint8_t> rgce = {0x39, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00};
  std::vector<PartFile> parts;
  parts.push_back({"[Content_Types].xml", StringToBytes(ContentTypesXml())});
  parts.push_back({"_rels/.rels", StringToBytes(PackageRelsXml())});
  parts.push_back({"xl/_rels/workbook.bin.rels", StringToBytes(WorkbookRelsXml())});
  parts.push_back({"xl/workbook.bin", WorkbookBin({NameRecord("ExtRate", rgce)})});
  parts.push_back({"xl/worksheets/sheet1.bin", SheetBinReal(1.0)});
  parts.push_back({"xl/worksheets/sheet2.bin", SheetBinReal(1.0)});

  const std::vector<std::uint8_t> archive = BuildZip(parts);
  auto result = read_xlsb(SpanOf(archive));
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message() << " | " << result.error().context();

  EXPECT_TRUE(result.value().workbook.defined_names().empty());
  EXPECT_EQ(result.value().undecoded_defined_name_count, 1U);
  EXPECT_EQ(result.value().undecoded_formula_count, 0U);
}
TEST(XlsbReader, AnUnnamedDefinedNameIsDroppedAndCounted) {
  // A name record with no name cannot be held; it is dropped and counted and the next name loads.
  const std::vector<std::uint8_t> rgce = {0x1E, 0x05, 0x00};
  std::vector<PartFile> parts;
  parts.push_back({"[Content_Types].xml", StringToBytes(ContentTypesXml())});
  parts.push_back({"_rels/.rels", StringToBytes(PackageRelsXml())});
  parts.push_back({"xl/_rels/workbook.bin.rels", StringToBytes(WorkbookRelsXml())});
  parts.push_back({"xl/workbook.bin", WorkbookBin({NameRecord("", rgce), NameRecord("Rate", rgce)})});
  parts.push_back({"xl/worksheets/sheet1.bin", SheetBinReal(1.0)});
  parts.push_back({"xl/worksheets/sheet2.bin", SheetBinReal(1.0)});

  const std::vector<std::uint8_t> archive = BuildZip(parts);
  auto result = read_xlsb(SpanOf(archive));
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message() << " | " << result.error().context();

  const std::vector<DefinedName>& names = result.value().workbook.defined_names();
  ASSERT_EQ(names.size(), 1U);
  EXPECT_EQ(names[0].name, "Rate");
  EXPECT_EQ(result.value().skipped_feature_count, 1U);
  EXPECT_EQ(result.value().undecoded_defined_name_count, 0U);
}
TEST(XlsbReader, ReversedAreaCornersInACellKeepTheirStoredOrder) {
  // A cell's PtgArea with its corners stored last-first reads as stored and evaluates over its bounding box; a save,
  // unedited or after an unrelated edit, writes the same corner bytes, and .xlsx writes the stored text, as Excel does.
  struct Row {
    std::uint32_t row_first, row_last;
    std::uint16_t col_first, col_last;
    const char* formula;
  };
  const Row rows[] = {
      {2U, 0U, 0xC005U, 0xC003U, "=SUM(F3:D1)"},
      {2U, 0U, 0x0003U, 0xC005U, "=SUM($D$3:F1)"},
      {0U, 2U, 0xC005U, 0xC003U, "=SUM(F1:D3)"},
  };
  for (const Row& r : rows) {
    SCOPED_TRACE(r.formula);
    std::vector<std::uint8_t> corners;
    AppendU32(corners, r.row_first);
    AppendU32(corners, r.row_last);
    for (const std::uint16_t col : {r.col_first, r.col_last}) {
      corners.push_back(static_cast<std::uint8_t>(col & 0xFFU));
      corners.push_back(static_cast<std::uint8_t>(col >> 8U));
    }
    std::vector<std::uint8_t> rgce = {0x25};
    rgce.insert(rgce.end(), corners.begin(), corners.end());
    rgce.insert(rgce.end(), {0x19, 0x10, 0x00, 0x00});  // PtgAttrSum
    std::vector<PartFile> parts;
    parts.push_back({"[Content_Types].xml", StringToBytes(ContentTypesXml())});
    parts.push_back({"_rels/.rels", StringToBytes(PackageRelsXml())});
    parts.push_back({"xl/_rels/workbook.bin.rels", StringToBytes(WorkbookRelsXml())});
    parts.push_back({"xl/workbook.bin", WorkbookBin()});
    parts.push_back({"xl/worksheets/sheet1.bin", SheetBinFmlaNum(7.0, rgce)});
    parts.push_back({"xl/worksheets/sheet2.bin", SheetBinReal(1.0)});
    const std::vector<std::uint8_t> archive = BuildZip(parts);
    auto result = read_xlsb(SpanOf(archive));
    ASSERT_TRUE(static_cast<bool>(result)) << result.error().message() << " | " << result.error().context();
    Workbook& wb = result.value().workbook;
    ASSERT_NE(wb.sheet(0).cell_at(0, 0), nullptr);
    EXPECT_EQ(wb.sheet(0).cell_at(0, 0)->formula_text, r.formula);
    EXPECT_EQ(result.value().undecoded_formula_count, 0U);

    const auto saved_corners = [&](const Workbook& book) {
      auto saved = write_xlsb(book);
      EXPECT_TRUE(static_cast<bool>(saved)) << saved.error().message();
      ZipReader zip;
      EXPECT_TRUE(static_cast<bool>(zip.open(SpanOf(saved.value()))));
      auto sheet = zip.read_entry("xl/worksheets/sheet1.bin");
      EXPECT_TRUE(static_cast<bool>(sheet));
      const std::vector<std::uint8_t> token = rgce;
      return std::search(sheet.value().begin(), sheet.value().end(), token.begin(), token.begin() + 13) !=
             sheet.value().end();
    };
    EXPECT_TRUE(saved_corners(wb));

    wb.sheet(0).set_cell_value(0U, 3U, Value::number(1.0));
    wb.sheet(0).set_cell_value(1U, 4U, Value::number(2.0));
    wb.sheet(0).set_cell_value(2U, 5U, Value::number(4.0));
    ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
    EXPECT_EQ(wb.sheet(0).cell_at(0, 0)->cached_value, Value::number(7.0));
    EXPECT_EQ(wb.sheet(0).cell_at(0, 0)->formula_text, r.formula);
    EXPECT_TRUE(saved_corners(wb));

    auto xlsx = write_ooxml(wb);
    ASSERT_TRUE(static_cast<bool>(xlsx)) << xlsx.error().message();
    ZipReader zip;
    ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(xlsx.value()))));
    auto sheet_xml = zip.read_entry("xl/worksheets/sheet1.xml");
    ASSERT_TRUE(static_cast<bool>(sheet_xml));
    const std::string text(sheet_xml.value().begin(), sheet_xml.value().end());
    EXPECT_NE(text.find(std::string("<f>") + (r.formula + 1) + "</f>"), std::string::npos) << text;
  }
}

// A stored cell number past the double range opens as #NULL!, as the .xlsx reader opens an overflowing `<v>`; each
// one is counted, and the resave reads back the same error.
TEST(XlsbReader, NonFiniteStoredCellNumbersOpenAsNull) {
  const std::vector<std::uint8_t> rgce = {0x1E, 0x05, 0x00};  // PtgInt 5
  const double kBad[] = {std::numeric_limits<double>::infinity(), -std::numeric_limits<double>::infinity(),
                         std::numeric_limits<double>::quiet_NaN()};
  for (const double bad : kBad) {
    std::vector<PartFile> parts;
    parts.push_back({"[Content_Types].xml", StringToBytes(ContentTypesXml())});
    parts.push_back({"_rels/.rels", StringToBytes(PackageRelsXml())});
    parts.push_back({"xl/_rels/workbook.bin.rels", StringToBytes(WorkbookRelsXml())});
    parts.push_back({"xl/workbook.bin", WorkbookBin()});
    parts.push_back({"xl/worksheets/sheet1.bin", SheetBinFmlaNum(bad, rgce)});
    parts.push_back({"xl/worksheets/sheet2.bin", SheetBinReal(bad)});
    const std::vector<std::uint8_t> archive = BuildZip(parts);
    auto result = read_xlsb(SpanOf(archive));
    ASSERT_TRUE(static_cast<bool>(result)) << result.error().message() << " | " << result.error().context();
    const Workbook& wb = result.value().workbook;
    const Cell* formula = wb.sheet(0).cell_at(0, 0);
    const Cell* literal = wb.sheet(1).cell_at(0, 0);
    ASSERT_NE(formula, nullptr);
    ASSERT_NE(literal, nullptr);
    EXPECT_EQ(formula->formula_text, "=5");
    EXPECT_EQ(formula->cached_value, Value::error(ErrorCode::Null));
    EXPECT_EQ(literal->cached_value, Value::error(ErrorCode::Null));
    EXPECT_EQ(result.value().skipped_feature_count, 2U);
    EXPECT_EQ(result.value().undecoded_formula_count, 0U);

    auto saved = write_xlsb(wb);
    ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
    auto again = read_xlsb(SpanOf(saved.value()));
    ASSERT_TRUE(static_cast<bool>(again)) << again.error().message();
    EXPECT_EQ(again.value().workbook.sheet(0).cell_at(0, 0)->cached_value, Value::error(ErrorCode::Null));
    EXPECT_EQ(again.value().workbook.sheet(1).cell_at(0, 0)->cached_value, Value::error(ErrorCode::Null));
    EXPECT_EQ(again.value().skipped_feature_count, 0U);
  }
}

// A number literal past the double range has no formula spelling, so the formula stays undecoded and the cell keeps
// its cached value.
TEST(XlsbReader, NonFiniteNumberLiteralLeavesTheFormulaUndecoded) {
  std::vector<std::uint8_t> rgce = {0x1F};  // PtgNum
  const double inf = std::numeric_limits<double>::infinity();
  std::uint8_t bytes[sizeof(double)];
  std::memcpy(bytes, &inf, sizeof(double));
  rgce.insert(rgce.end(), bytes, bytes + sizeof(double));
  std::vector<PartFile> parts;
  parts.push_back({"[Content_Types].xml", StringToBytes(ContentTypesXml())});
  parts.push_back({"_rels/.rels", StringToBytes(PackageRelsXml())});
  parts.push_back({"xl/_rels/workbook.bin.rels", StringToBytes(WorkbookRelsXml())});
  parts.push_back({"xl/workbook.bin", WorkbookBin()});
  parts.push_back({"xl/worksheets/sheet1.bin", SheetBinFmlaNum(3.0, rgce)});
  parts.push_back({"xl/worksheets/sheet2.bin", SheetBinReal(1.0)});
  const std::vector<std::uint8_t> archive = BuildZip(parts);
  auto result = read_xlsb(SpanOf(archive));
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message() << " | " << result.error().context();
  const Cell* c = result.value().workbook.sheet(0).cell_at(0, 0);
  ASSERT_NE(c, nullptr);
  EXPECT_TRUE(c->formula_text.empty());
  EXPECT_EQ(c->cached_value, Value::number(3.0));
  EXPECT_EQ(result.value().undecoded_formula_count, 1U);
}

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
