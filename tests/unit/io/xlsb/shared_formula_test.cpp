// Shared formulas in `.xlsb`: every member of a `BrtShrFmla` group holds a lone `PtgExp`, and the group's
// tokens resolve against each member. Against the Excel-saved `xlsb_shared_formula_groups.xlsb` (one sheet per
// way of making a group; Excel writes `BrtShrFmla` for the 2-D block on sheet `blk` and individual formulas for
// the single-column groups) and against synthetic sheets for the record orders Excel does not produce.

#include <cstdint>
#include <string>
#include <vector>

#include "cell.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/writer.h"
#include "reader_test_helpers.h"
#include "sheet.h"
#include "support/roundtrip_symmetry.h"
#include "value.h"
#include "workbook.h"
#include "zip_repack_helpers.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon {
namespace io {
namespace xlsb {
namespace {
using namespace reader_test_support;

struct Expect {
  std::uint32_t row;
  std::uint32_t col;
  const char* formula;
  double value;
};

// Sheet `blk`: =A2*10 entered over C2:E3 (A = 1, 2; B = 10, 20).
const Expect kBlock[] = {
    {1, 2, "=A2*10", 10.0}, {1, 3, "=B2*10", 100.0}, {1, 4, "=C2*10", 100.0},
    {2, 2, "=A3*10", 20.0}, {2, 3, "=B3*10", 200.0}, {2, 4, "=C3*10", 200.0},
};

Workbook LoadFixture(std::uint32_t* undecoded = nullptr) {
  const std::vector<std::uint8_t> bytes =
      ReadFixtureFile(std::string(FORMULON_FIXTURES_DIR) + "/excel/xlsb_shared_formula_groups.xlsb");
  auto result = read_xlsb(test::span_of(bytes));
  EXPECT_TRUE(static_cast<bool>(result)) << (result ? "" : result.error().message);
  if (!result) {
    return Workbook::create_empty();
  }
  if (undecoded != nullptr) {
    *undecoded = result.value().undecoded_formula_count;
  }
  return std::move(result.value().workbook);
}

void ExpectBlock(const Workbook& wb, bool values) {
  const Sheet* sheet = wb.sheet_by_name("blk");
  ASSERT_NE(sheet, nullptr);
  for (const Expect& e : kBlock) {
    SCOPED_TRACE(e.formula);
    const Cell* cell = sheet->cell_at(e.row, e.col);
    ASSERT_NE(cell, nullptr);
    EXPECT_EQ(cell->formula_text, e.formula);
    if (values) {
      ASSERT_TRUE(cell->cached_value.is_number());
      EXPECT_EQ(cell->cached_value.as_number(), e.value);
    }
  }
}

TEST(XlsbSharedFormula, BlockMembersLoadTheirOwnFormulaAndCachedValue) {
  std::uint32_t undecoded = 1;
  const Workbook wb = LoadFixture(&undecoded);
  EXPECT_EQ(undecoded, 0U);
  ExpectBlock(wb, /*values=*/true);
  // A single-column group, written as individual formulas, loads as before.
  const Sheet* rng = wb.sheet_by_name("rng");
  ASSERT_NE(rng, nullptr);
  ASSERT_NE(rng->cell_at(3, 2), nullptr);
  EXPECT_EQ(rng->cell_at(3, 2)->formula_text, "=A4*10");
}

TEST(XlsbSharedFormula, BlockMembersRecalculate) {
  Workbook wb = LoadFixture();
  const std::size_t blk = wb.sheet_index_by_name("blk");
  ASSERT_NE(blk, Workbook::kNoSheet);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(blk, 1, 0, Value::number(5.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  const Sheet& sheet = wb.sheet(blk);
  ASSERT_TRUE(sheet.cell_at(1, 2)->cached_value.is_number());
  EXPECT_EQ(sheet.cell_at(1, 2)->cached_value.as_number(), 50.0);
  EXPECT_EQ(sheet.cell_at(1, 4)->cached_value.as_number(), 500.0);
  EXPECT_EQ(sheet.cell_at(2, 4)->cached_value.as_number(), 200.0);
}

TEST(XlsbSharedFormula, BlockMembersSurviveAResave) {
  const Workbook wb = LoadFixture();
  auto xlsb = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(xlsb));
  auto again = read_xlsb(test::span_of(xlsb.value()));
  ASSERT_TRUE(static_cast<bool>(again));
  ExpectBlock(again.value().workbook, /*values=*/true);
  auto xlsx = write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(xlsx));
  auto opened = read_ooxml(test::span_of(xlsx.value()));
  ASSERT_TRUE(static_cast<bool>(opened));
  ExpectBlock(opened.value().workbook, /*values=*/true);
}

// Synthetic sheets: records in the order given, each FmlaNum cell under the row header before it.
std::vector<std::uint8_t> Exp(std::uint32_t row) {
  std::vector<std::uint8_t> rgce{0x01};
  AppendU32(rgce, row);
  return rgce;
}

// `PtgRefN` (value class) two columns left of the member, `PtgInt 10`, `PtgMul`: =<col-2><row>*10.
const std::vector<std::uint8_t> kTimesTen = {0x4C, 0x00, 0x00, 0x00, 0x00, 0xFE, 0xFF, 0x1E, 0x0A, 0x00, 0x05};

void RowHdr(std::vector<std::uint8_t>& body, std::uint32_t row) {
  std::vector<std::uint8_t> p;
  AppendU32(p, row);
  AppendRecord(body, 0, p);
}

void FmlaNum(std::vector<std::uint8_t>& body, std::uint32_t col, double cached, const std::vector<std::uint8_t>& rgce) {
  std::vector<std::uint8_t> p;
  AppendU32(p, col);
  AppendU32(p, 0);  // iStyleRef + fPhShow
  AppendDouble(p, cached);
  p.push_back(0);
  p.push_back(0);  // grbitFlags
  AppendU32(p, static_cast<std::uint32_t>(rgce.size()));
  p.insert(p.end(), rgce.begin(), rgce.end());
  AppendU32(p, 0);  // cb
  AppendRecord(body, 9, p);
}

void Real(std::vector<std::uint8_t>& body, std::uint32_t col, double v) {
  std::vector<std::uint8_t> p;
  AppendU32(p, col);
  AppendU32(p, 0);
  AppendDouble(p, v);
  AppendRecord(body, 5, p);
}

// BrtShrFmla (427) or, with `array`, BrtArrFmla (426, one flag byte after the RfX).
void RangeFormula(std::vector<std::uint8_t>& body, bool array, std::uint32_t r0, std::uint32_t r1, std::uint32_t c0,
                  std::uint32_t c1, const std::vector<std::uint8_t>& rgce) {
  std::vector<std::uint8_t> p;
  AppendU32(p, r0);
  AppendU32(p, r1);
  AppendU32(p, c0);
  AppendU32(p, c1);
  if (array) {
    AppendU8(p, 0);
  }
  AppendU32(p, static_cast<std::uint32_t>(rgce.size()));
  p.insert(p.end(), rgce.begin(), rgce.end());
  AppendU32(p, 0);
  AppendRecord(body, array ? 426 : 427, p);
}

Workbook LoadSheet(const std::vector<std::uint8_t>& data) {
  std::vector<std::uint8_t> body;
  AppendRecord(body, 129, {});  // BrtBeginSheet
  AppendRecord(body, 145, {});  // BrtBeginSheetData
  body.insert(body.end(), data.begin(), data.end());
  AppendRecord(body, 146, {});  // BrtEndSheetData
  AppendRecord(body, 130, {});  // BrtEndSheet
  std::vector<PartFile> parts;
  parts.push_back({"[Content_Types].xml", StringToBytes(ContentTypesXml())});
  parts.push_back({"_rels/.rels", StringToBytes(PackageRelsXml())});
  parts.push_back({"xl/_rels/workbook.bin.rels", StringToBytes(WorkbookRelsXml())});
  parts.push_back({"xl/workbook.bin", WorkbookBin()});
  parts.push_back({"xl/worksheets/sheet1.bin", body});
  parts.push_back({"xl/worksheets/sheet2.bin", SheetBinReal(1.0)});
  auto result = read_xlsb(SpanOf(BuildZip(parts)));
  EXPECT_TRUE(static_cast<bool>(result)) << (result ? "" : result.error().message);
  return result ? std::move(result.value().workbook) : Workbook::create_empty();
}

// Values 1 and 2 in A1:A2; C1:C2 a shared group of =A1*10 (master C1) in the order `late` picks.
std::vector<std::uint8_t> TwoRowGroup(bool with_record, bool late) {
  std::vector<std::uint8_t> d;
  RowHdr(d, 0);
  Real(d, 0, 1.0);
  FmlaNum(d, 2, 10.0, Exp(0));
  if (with_record && !late) {
    RangeFormula(d, false, 0, 1, 2, 2, kTimesTen);
  }
  RowHdr(d, 1);
  Real(d, 0, 2.0);
  FmlaNum(d, 2, 20.0, Exp(0));
  if (with_record && late) {
    RangeFormula(d, false, 0, 1, 2, 2, kTimesTen);
  }
  return d;
}

TEST(XlsbSharedFormula, RecordAfterTheMembersStillResolvesThem) {
  const Workbook wb = LoadSheet(TwoRowGroup(true, /*late=*/true));
  EXPECT_EQ(wb.sheet(0).cell_at(0, 2)->formula_text, "=A1*10");
  EXPECT_EQ(wb.sheet(0).cell_at(1, 2)->formula_text, "=A2*10");
  EXPECT_EQ(wb.sheet(0).cell_at(1, 2)->cached_value.as_number(), 20.0);
}

TEST(XlsbSharedFormula, MemberWithoutItsRecordKeepsTheCachedValue) {
  const Workbook wb = LoadSheet(TwoRowGroup(false, false));
  for (std::uint32_t row = 0; row < 2; ++row) {
    const Cell* cell = wb.sheet(0).cell_at(row, 2);
    ASSERT_NE(cell, nullptr);
    EXPECT_TRUE(cell->formula_text.empty());
    EXPECT_EQ(cell->cached_value.as_number(), 10.0 * (row + 1));
  }
}

TEST(XlsbSharedFormula, PtgExpNamingAnotherRowIsNotResolved) {
  std::vector<std::uint8_t> d;
  RowHdr(d, 0);
  FmlaNum(d, 2, 10.0, Exp(0));
  RangeFormula(d, false, 0, 1, 2, 2, kTimesTen);
  RowHdr(d, 1);
  FmlaNum(d, 2, 7.0, Exp(5));
  const Workbook wb = LoadSheet(d);
  EXPECT_EQ(wb.sheet(0).cell_at(0, 2)->formula_text, "=A1*10");
  EXPECT_TRUE(wb.sheet(0).cell_at(1, 2)->formula_text.empty());
  EXPECT_EQ(wb.sheet(0).cell_at(1, 2)->cached_value.as_number(), 7.0);
}

TEST(XlsbSharedFormula, ArrayFormulaCellsAreNotTakenByASharedRecord) {
  // A legacy array formula of =7 over E1:E2 whose shells name row 0, with a shared record over the same cells
  // and row: the array formula's cells load exactly as they do without it.
  const auto sheet = [](bool with_shared) {
    std::vector<std::uint8_t> d;
    RowHdr(d, 0);
    FmlaNum(d, 4, 7.0, Exp(0));
    RangeFormula(d, true, 0, 1, 4, 4, {0x1E, 0x07, 0x00});
    if (with_shared) {
      RangeFormula(d, false, 0, 1, 4, 4, kTimesTen);
    }
    RowHdr(d, 1);
    FmlaNum(d, 4, 7.0, Exp(0));
    return d;
  };
  const Workbook plain = LoadSheet(sheet(false));
  const Workbook both = LoadSheet(sheet(true));
  for (std::uint32_t row = 0; row < 2; ++row) {
    const Cell* want = plain.sheet(0).cell_at(row, 4);
    const Cell* got = both.sheet(0).cell_at(row, 4);
    ASSERT_EQ(want == nullptr, got == nullptr);
    if (want != nullptr) {
      EXPECT_EQ(got->formula_text, want->formula_text);
    }
  }
  ASSERT_NE(both.sheet(0).cell_at(0, 4), nullptr);
  EXPECT_FALSE(both.sheet(0).cell_at(0, 4)->formula_text.empty());
}

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
