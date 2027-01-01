#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <iterator>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "cell.h"
#include "defined_name.h"
#include "eval/formula_entry.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "formula_tree.h"
#include "gtest/gtest.h"
#include "io/dynamic_array_formula.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/record.h"
#include "io/xlsb/writer.h"
#include "io/zip_reader.h"
#include "parser/ast.h"
#include "passthrough_part.h"
#include "sheet.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"
#include "writer_test_helpers.h"
namespace formulon {
namespace io {
namespace xlsb {
namespace {
// Ptg class byte at the formula's own root position, as in real
// Excel 365 `.xlsb` output (spill anchors and a workbook-qualified name): a
// bare reference
// that is the *entire* formula body -- nothing else consumes it -- is
// written in value class, not reference class. A reference-class token
// cannot stand alone as a formula's result; without this a cell whose
// whole formula is a bare range reference reads back `#VALUE!` in Excel.
// A reference used as a function argument, or as an operand the `:` fast
// path collapses into an Area/Area3d from within an otherwise-nested
// position, is unaffected -- see the "stays reference class" tests below.
namespace {

// Returns the `rgce` bytes of the first `BrtArrFmla` record whose `colFirst`
// equals `want_col`, or an empty vector if none matches.
std::vector<std::uint8_t> FindArrFmlaRgce(const std::vector<std::uint8_t>& sheet_bytes, std::uint32_t want_col) {
  ByteSpan cursor = SpanOf(sheet_bytes);
  while (cursor.size > 0U) {
    auto record_or = read_record(cursor);
    if (!record_or) {
      return {};
    }
    if (record_or.value().type != static_cast<std::uint16_t>(XlsbRecordType::BrtArrFmla)) {
      continue;
    }
    ByteSpan p = record_or.value().payload;
    auto rw_first_or = read_u32(p);
    auto rw_last_or = read_u32(p);
    auto col_first_or = read_u32(p);
    auto col_last_or = read_u32(p);
    (void)rw_first_or;
    (void)rw_last_or;
    (void)col_last_or;
    if (!col_first_or || col_first_or.value() != want_col) {
      continue;
    }
    if (p.size < 1) {
      return {};
    }
    p.data += 1;  // flag byte
    p.size -= 1;
    auto cce_or = read_u32(p);
    if (!cce_or || cce_or.value() > p.size) {
      return {};
    }
    return std::vector<std::uint8_t>(p.data, p.data + cce_or.value());
  }
  return {};
}

// Returns the `rgce` bytes of the `BrtFmlaNum` record at `want_col` (a
// plain, non-array formula cell), or an empty vector if none matches.
std::vector<std::uint8_t> FindFmlaNumRgce(const std::vector<std::uint8_t>& sheet_bytes, std::uint32_t want_col) {
  ByteSpan cursor = SpanOf(sheet_bytes);
  while (cursor.size > 0U) {
    auto record_or = read_record(cursor);
    if (!record_or) {
      return {};
    }
    if (record_or.value().type != static_cast<std::uint16_t>(XlsbRecordType::BrtFmlaNum)) {
      continue;
    }
    ByteSpan p = record_or.value().payload;
    auto col_or = read_u32(p);
    if (!col_or || col_or.value() != want_col) {
      continue;
    }
    // Skip iStyleRef(3) + fPhShow(1) + the double value(8) + grbitFlags(2).
    if (p.size < 14) {
      return {};
    }
    p.data += 14;
    p.size -= 14;
    auto cce_or = read_u32(p);
    if (!cce_or || cce_or.value() > p.size) {
      return {};
    }
    return std::vector<std::uint8_t>(p.data, p.data + cce_or.value());
  }
  return {};
}
}  // namespace

// A cell keeping a tree saves from it; one keeping none (Excel refuses a
// qualified built-in callee at entry, so no tree is kept) is parsed at save.
TEST(XlsbWriter, FormulasWithAndWithoutAKeptTreeSaveTheirText) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=SUM(1,2)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 0U, "=Sheet1!SUM(1)")));
  const Cell* kept = wb.sheet(0U).cell_at(0U, 0U);
  const Cell* unkept = wb.sheet(0U).cell_at(1U, 0U);
  ASSERT_NE(kept, nullptr);
  ASSERT_NE(unkept, nullptr);
  EXPECT_NE(kept->tree, nullptr);
  EXPECT_EQ(unkept->tree, nullptr);

  Arena arena;
  EXPECT_EQ(formula_root_for_save(*kept, arena), &kept->tree->root());
  const parser::AstNode* parsed = formula_root_for_save(*unkept, arena);
  ASSERT_NE(parsed, nullptr);
  EXPECT_EQ(parsed->kind(), parser::NodeKind::LambdaCall);
  Cell bad;
  bad.formula_text = "=SUM(";
  EXPECT_EQ(formula_root_for_save(bad, arena), nullptr);
  EXPECT_EQ(formula_root_for_save(Cell{}, arena), nullptr);

  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message() << " | " << bytes_or.error().context();
  auto read = read_xlsb(SpanOf(bytes_or.value()));
  ASSERT_TRUE(static_cast<bool>(read)) << read.error().message();
  const Sheet& back = read.value().workbook.sheet(0U);
  ASSERT_NE(back.cell_at(0U, 0U), nullptr);
  ASSERT_NE(back.cell_at(1U, 0U), nullptr);
  EXPECT_EQ(back.cell_at(0U, 0U)->formula_text, "=SUM(1,2)");
  // The engine's current xlsb round trip reads the call back as an implicit
  // intersection; not verified against what Excel stores or shows.
  EXPECT_EQ(back.cell_at(1U, 0U)->formula_text, "=@Sheet1!SUM(1)");
}

// Typed entry keeps the parse it read (respelled numbers, case, the R1C1
// re-read); the tree it hands the cell is the tree of the stored text, which
// assertion builds check at save.
TEST(XlsbWriter, EnteredFormulasSaveFromTheTreeTheirEntryKept) {
  Workbook wb = Workbook::create();
  eval::EnteredSpellings calls;
  const char* const formulas[] = {"=A1 + 1.50", "=c1", "=sum(A1:B2)", "=R1C2+1", "=@A1:A3", "={1,2;3,4}"};
  std::vector<std::string> stored_texts;
  std::uint32_t row = 0U;
  for (const char* formula : formulas) {
    SCOPED_TRACE(formula);
    std::string stored;
    parser::ParseFailure failure;
    PreparedFormula parsed;
    ASSERT_EQ(eval::enter_cell_formula(wb, calls, 0, row, 0U, formula, &stored, &failure, &parsed),
              eval::EntryResult::kStored);
    ASSERT_TRUE(static_cast<bool>(
        wb.set_cell_formula(0, row, 0U, wb.prepare_formula(stored, Workbook::FormulaSource::kEntered, &parsed))));
    ASSERT_NE(wb.sheet(0U).cell_at(row, 0U)->tree, nullptr);
    stored_texts.push_back(wb.sheet(0U).cell_at(row, 0U)->formula_text);
    ++row;
  }
  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message() << " | " << bytes_or.error().context();
  auto read = read_xlsb(SpanOf(bytes_or.value()));
  ASSERT_TRUE(static_cast<bool>(read)) << read.error().message();
  for (std::uint32_t r = 0; r < row; ++r) {
    const Cell* back = read.value().workbook.sheet(0U).cell_at(r, 0U);
    ASSERT_NE(back, nullptr) << r;
    EXPECT_EQ(back->formula_text, stored_texts[r]) << r;
  }
}

TEST(XlsbWriter, RootLevelSameSheetRangeUsesValueClassArea) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("Sheet1"));
  sheet.set_cell_formula(1U, 2U, "=A10:A11");  // C2
  ASSERT_TRUE(sheet.commit_spill(1U, 2U, 2U, 1U, {Value::number(5.0), Value::number(7.0)}));

  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message() << " | " << bytes_or.error().context();
  ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(bytes_or.value()))));
  auto sheet_or = zip.read_entry("xl/worksheets/sheet1.bin");
  ASSERT_TRUE(static_cast<bool>(sheet_or));

  const std::vector<std::uint8_t> rgce = FindArrFmlaRgce(sheet_or.value(), 2U);
  ASSERT_FALSE(rgce.empty());
  EXPECT_EQ(rgce[0], 0x45U);  // PtgArea, value class (0x25 | value-class bit)
}

TEST(XlsbWriter, RootLevelCrossSheetRangeUsesValueClassArea3d) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  Sheet& sheet2 = wb.sheet(wb.add_sheet("Sheet2"));
  sheet2.set_cell_formula(1U, 1U, "=Sheet1!A10:A11");  // B2
  ASSERT_TRUE(sheet2.commit_spill(1U, 1U, 2U, 1U, {Value::number(5.0), Value::number(7.0)}));

  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message() << " | " << bytes_or.error().context();
  ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(bytes_or.value()))));
  auto sheet_or = zip.read_entry("xl/worksheets/sheet2.bin");
  ASSERT_TRUE(static_cast<bool>(sheet_or));

  const std::vector<std::uint8_t> rgce = FindArrFmlaRgce(sheet_or.value(), 1U);
  ASSERT_FALSE(rgce.empty());
  EXPECT_EQ(rgce[0], 0x5BU);  // PtgArea3d, value class (0x3B | value-class bit)
}

TEST(XlsbWriter, RootLevelSingleCellReferenceUsesValueClassRef) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("Sheet1"));
  sheet.set_cell_formula(1U, 2U, "=A10");  // C2, plain (non-array) formula cell

  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message() << " | " << bytes_or.error().context();
  ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(bytes_or.value()))));
  auto sheet_or = zip.read_entry("xl/worksheets/sheet1.bin");
  ASSERT_TRUE(static_cast<bool>(sheet_or));

  const std::vector<std::uint8_t> rgce = FindFmlaNumRgce(sheet_or.value(), 2U);
  ASSERT_FALSE(rgce.empty());
  EXPECT_EQ(rgce[0], 0x44U);  // PtgRef, value class (0x24 | value-class bit)
}

TEST(XlsbWriter, RootLevelCrossSheetSingleCellReferenceUsesValueClassRef3d) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  Sheet& sheet2 = wb.sheet(wb.add_sheet("Sheet2"));
  sheet2.set_cell_formula(1U, 2U, "=Sheet1!A10");  // C2

  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message() << " | " << bytes_or.error().context();
  ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(bytes_or.value()))));
  auto sheet_or = zip.read_entry("xl/worksheets/sheet2.bin");
  ASSERT_TRUE(static_cast<bool>(sheet_or));

  const std::vector<std::uint8_t> rgce = FindFmlaNumRgce(sheet_or.value(), 2U);
  ASSERT_FALSE(rgce.empty());
  EXPECT_EQ(rgce[0], 0x5AU);  // PtgRef3d, value class (0x3A | value-class bit)
}

TEST(XlsbWriter, NestedRangeArgumentStaysReferenceClass) {
  // A reference consumed as a function argument is unaffected by the
  // root-position promotion above: it must stay reference class, exactly
  // as before. Real Excel 365 reads a value/array-class 3-D reference used
  // this way as `#REF!`.
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("Sheet1"));
  sheet.set_cell_formula(1U, 2U, "=SUM(A10:A11)");  // C2, plain (non-array) formula cell

  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message() << " | " << bytes_or.error().context();
  ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(bytes_or.value()))));
  auto sheet_or = zip.read_entry("xl/worksheets/sheet1.bin");
  ASSERT_TRUE(static_cast<bool>(sheet_or));

  const std::vector<std::uint8_t> rgce = FindFmlaNumRgce(sheet_or.value(), 2U);
  ASSERT_FALSE(rgce.empty());
  EXPECT_EQ(rgce[0], 0x25U);  // PtgArea, reference class -- SUM's argument
}

TEST(XlsbWriter, RootLevelChainedRangeWithDefinedNameWrapsInValueClassMemFunc) {
  // The general (non-collapsible) form of a `:` range at root position:
  // one endpoint is a defined name, so the fast-path Area/Area3d collapse
  // in `emit_range` does not apply. For an Excel 365 cell
  // `=Sheet1!A10:Book!Rng`: real Excel wraps `operand + operand +
  // PtgRange` in a value-class `PtgMemFunc` ("function returns a range",
  // per ptg.h) carrying the wrapped run's byte length ahead of it, because
  // `PtgRange` itself carries no class bits to promote directly.
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("Sheet1"));
  DefinedName dn;
  dn.name = "Rng";
  dn.formula = "$A$10:$A$11";
  dn.local_sheet_id = -1;
  wb.set_defined_names({dn});
  sheet.set_cell_formula(1U, 2U, "=A10:Rng");  // C2
  ASSERT_TRUE(sheet.commit_spill(1U, 2U, 2U, 1U, {Value::number(5.0), Value::number(7.0)}));

  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message() << " | " << bytes_or.error().context();
  ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(bytes_or.value()))));
  auto sheet_or = zip.read_entry("xl/worksheets/sheet1.bin");
  ASSERT_TRUE(static_cast<bool>(sheet_or));

  const std::vector<std::uint8_t> rgce = FindArrFmlaRgce(sheet_or.value(), 2U);
  ASSERT_GE(rgce.size(), 3U);
  EXPECT_EQ(rgce[0], 0x49U);  // PtgMemFunc, value class (0x29 | value-class bit)
  const std::uint16_t wrapped_len = static_cast<std::uint16_t>(rgce[1] | (rgce[2] << 8U));
  ASSERT_EQ(static_cast<std::size_t>(wrapped_len), rgce.size() - 3U);
  EXPECT_EQ(rgce.back(), 0x11U);  // the wrapped run ends with PtgRange (`:`)
}

TEST(XlsbWriter, RangeAcrossLocalSheetsIsAMemFuncChain) {
  // Excel saves `SUM(A1:Data!B2)` as PtgMemFunc { PtgRef, PtgRef3d, PtgRange }, both references reference class.
  Workbook wb = Workbook::create_empty();
  const std::size_t first = wb.add_sheet("Sheet1");
  wb.add_sheet("Data");
  wb.sheet(first).set_cell_formula(0U, 6U, "=SUM(A1:Data!B2)");  // G1

  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message() << " | " << bytes_or.error().context();
  ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(bytes_or.value()))));
  auto sheet_or = zip.read_entry("xl/worksheets/sheet1.bin");
  ASSERT_TRUE(static_cast<bool>(sheet_or));

  const std::vector<std::uint8_t> rgce = FindFmlaNumRgce(sheet_or.value(), 6U);
  const std::vector<std::uint8_t> excel = {0x29, 0x11, 0x00, 0x24, 0x00, 0x00, 0x00, 0x00, 0x00, 0xC0, 0x3A, 0x00,
                                           0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0xC0, 0x11, 0x19, 0x10, 0x00, 0x00};
  EXPECT_EQ(rgce, excel);
}

namespace {

// Returns the `rgce` bytes of the `BrtName` record spelling `want_name`, or
// an empty vector if none matches.
std::vector<std::uint8_t> FindNameRgce(const std::vector<std::uint8_t>& workbook_bin, std::string_view want_name) {
  ByteSpan cursor = SpanOf(workbook_bin);
  while (cursor.size > 0U) {
    auto record_or = read_record(cursor);
    if (!record_or) {
      return {};
    }
    if (record_or.value().type != static_cast<std::uint16_t>(XlsbRecordType::BrtName)) {
      continue;
    }
    ByteSpan p = record_or.value().payload;
    if (p.size < 9U) {
      return {};
    }
    p.data += 9;  // grbit(4) + chKey(1) + itab(4)
    p.size -= 9;
    auto cch_or = read_u32(p);
    if (!cch_or || cch_or.value() * 2U > p.size) {
      return {};
    }
    std::string decoded;
    decoded.reserve(cch_or.value());
    for (std::uint32_t i = 0; i < cch_or.value(); ++i) {
      decoded.push_back(static_cast<char>(p.data[i * 2U]));
    }
    p.data += cch_or.value() * 2U;
    p.size -= cch_or.value() * 2U;
    auto cce_or = read_u32(p);
    if (!cce_or || cce_or.value() > p.size) {
      return {};
    }
    if (decoded != want_name) {
      continue;
    }
    return std::vector<std::uint8_t>(p.data, p.data + cce_or.value());
  }
  return {};
}

// Returns the first nine payload bytes (grbit, chKey, itab) of the `BrtName`
// record spelling `want_name`, or an empty vector if none matches.
std::vector<std::uint8_t> FindNameRecordPrefix(const std::vector<std::uint8_t>& workbook_bin,
                                               std::string_view want_name) {
  ByteSpan cursor = SpanOf(workbook_bin);
  while (cursor.size > 0U) {
    auto record_or = read_record(cursor);
    if (!record_or) {
      return {};
    }
    const ByteSpan p = record_or.value().payload;
    if (record_or.value().type != static_cast<std::uint16_t>(XlsbRecordType::BrtName) || p.size < 13U) {
      continue;
    }
    const std::uint32_t cch = static_cast<std::uint32_t>(p.data[9]) | (static_cast<std::uint32_t>(p.data[10]) << 8);
    if (cch != want_name.size() || p.size < 13U + cch * 2U) {
      continue;
    }
    std::string decoded;
    for (std::uint32_t i = 0; i < cch; ++i) {
      decoded.push_back(static_cast<char>(p.data[13U + i * 2U]));
    }
    if (decoded == want_name) {
      return std::vector<std::uint8_t>(p.data, p.data + 9);
    }
  }
  return {};
}

// Returns `xl/workbook.bin`'s `BrtWbView` `itabCur` field (u32 at payload
// offset 24), or `0xFFFFFFFF` if the record is missing or truncated.
std::uint32_t FindItabCur(const std::vector<std::uint8_t>& workbook_bin) {
  ByteSpan cursor = SpanOf(workbook_bin);
  while (cursor.size > 0U) {
    auto record_or = read_record(cursor);
    if (!record_or) {
      return 0xFFFFFFFFU;
    }
    if (record_or.value().type != 158U) {  // BrtWbView
      continue;
    }
    ByteSpan p = record_or.value().payload;
    if (p.size < 28U) {
      return 0xFFFFFFFFU;
    }
    p.data += 24;
    auto itab_or = read_u32(p);
    return itab_or ? itab_or.value() : 0xFFFFFFFFU;
  }
  return 0xFFFFFFFFU;
}

}  // namespace

TEST(XlsbWriter, DefinedNameBodyRootReferenceStaysReferenceClass) {
  // For an Excel 365 BrtName "Rng" (=Sheet1!$A$10:$A$11):
  // unlike a cell formula, a defined
  // name's own body keeps reference class at its root.
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  DefinedName dn;
  dn.name = "Rng";
  dn.formula = "Sheet1!$A$10:$A$11";
  dn.local_sheet_id = -1;
  wb.set_defined_names({dn});

  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message() << " | " << bytes_or.error().context();
  ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(bytes_or.value()))));
  auto wb_bin_or = zip.read_entry("xl/workbook.bin");
  ASSERT_TRUE(static_cast<bool>(wb_bin_or));

  const std::vector<std::uint8_t> rgce = FindNameRgce(wb_bin_or.value(), "Rng");
  const std::vector<std::uint8_t> want = {0x3B, 0x00, 0x00, 0x09, 0x00, 0x00, 0x00, 0x0A,
                                          0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00};
  EXPECT_EQ(rgce, want);
}

TEST(XlsbWriter, ItabCurMatchesTheActiveSheet) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  wb.set_active_sheet(static_cast<std::uint32_t>(wb.add_sheet("Sheet2")));

  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message() << " | " << bytes_or.error().context();
  ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(bytes_or.value()))));
  auto wb_bin_or = zip.read_entry("xl/workbook.bin");
  ASSERT_TRUE(static_cast<bool>(wb_bin_or));

  EXPECT_EQ(FindItabCur(wb_bin_or.value()), 1U);
}

TEST(XlsbWriter, ItabCurIsZeroWhenNoSheetIsTabSelected) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  wb.add_sheet("Sheet2");

  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message() << " | " << bytes_or.error().context();
  ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(bytes_or.value()))));
  auto wb_bin_or = zip.read_entry("xl/workbook.bin");
  ASSERT_TRUE(static_cast<bool>(wb_bin_or));

  EXPECT_EQ(FindItabCur(wb_bin_or.value()), 0U);
}

TEST(XlsbWriter, RealFormulaRoundTripsAsFormulaCell) {
  // An engine-authored formula encodes to a Ptg stream, survives the
  // write, and decodes back to the same formula text on read.
  Workbook wb = Workbook::create_empty();
  Sheet& s = wb.sheet(wb.add_sheet("F"));
  s.set_cell_formula(2U, 3U, "=A1+B2*3");

  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message() << " | " << bytes_or.error().context();

  auto read_or = read_xlsb(SpanOf(bytes_or.value()));
  ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message() << " | " << read_or.error().context();

  const Cell* c = read_or.value().workbook.sheet(0).cell_at(2U, 3U);
  ASSERT_NE(c, nullptr);
  EXPECT_EQ(c->formula_text, "=A1+B2*3");
}

TEST(XlsbWriter, RespelledLiteralsRoundTripWithIdenticalFormulaText) {
  // Entered text stores its literals respelled; the Ptg stream reads back
  // as that same text, including a sign the entry kept (`=++5` -> `=+5`,
  // `=--0` -> `=-0`).
  struct Case {
    const char* typed;
    const char* stored;
  };
  const Case kCases[] = {
      {"=1.50+1E21*2.5E-18", "=1.5+1E+21*0.0000000000000000025"},
      {"=1E20-1E-20", "=100000000000000000000-1E-20"},
      {"=++5", "=+5"},
      {"=--0", "=-0"},
      {"=--5", "=--5"},
      {"=+-5", "=+-5"},
      {"=1-+5", "=1-5"},
      {"=-5^2", "=-5^2"},
      {"=SUM(-0,+1)", "=SUM(0,1)"},
      {"={+5,-0,1.50}", "={5,0,1.5}"},
  };
  Workbook wb = Workbook::create_empty();
  const std::size_t sheet = wb.add_sheet("F");
  std::uint32_t row = 0U;
  for (const Case& c : kCases) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(sheet, row, 0U, c.typed)));
    EXPECT_EQ(wb.sheet(sheet).cell_at(row, 0U)->formula_text, c.stored);
    ++row;
  }

  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message() << " | " << bytes_or.error().context();
  auto read_or = read_xlsb(SpanOf(bytes_or.value()));
  ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message() << " | " << read_or.error().context();
  const Sheet& rt = read_or.value().workbook.sheet(0);
  row = 0U;
  for (const Case& c : kCases) {
    const Cell* cell = rt.cell_at(row, 0U);
    ASSERT_NE(cell, nullptr) << c.typed;
    EXPECT_EQ(cell->formula_text, c.stored) << c.typed;
    ++row;
  }
}

// On Excel 365: it saves
// `S!Name` that neither `S` nor the workbook defines against an empty stub
// scoped to `S`, never against another sheet's definition, so `Sheet2!SVal`
// stays #NAME? while only Sheet1 defines SVal.
TEST(XlsbWriter, SheetQualifiedNamesKeepTheirQualifierAndScope) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  wb.add_sheet("Sheet2");
  DefinedName dn;
  dn.name = "SVal";
  dn.formula = "9";
  dn.local_sheet_id = 0;
  wb.set_defined_names({dn});
  struct Case {
    const char* formula;
    Value want;
  };
  const Case cases[] = {
      {"=Sheet2!SVal", Value::error(ErrorCode::Name)},      {"=Sheet1!SVal", Value::number(9.0)},
      {"=Sheet1!NOSUCH(1)", Value::error(ErrorCode::Name)}, {"=Sheet2!NOSUCH(1)", Value::error(ErrorCode::Name)},
      {"=NOSUCH(1)", Value::error(ErrorCode::Name)},        {"=Sheet1!A1(1)", Value::error(ErrorCode::Ref)},
      {"=$9:$9(1)", Value::error(ErrorCode::Ref)},          {"=Sheet1!D:D(1)", Value::error(ErrorCode::Ref)},
      {"=LE:NA()", Value::error(ErrorCode::Ref)},           {"=NA:NA(1)", Value::error(ErrorCode::Ref)},
      {"=LET(LE,5,LE:LE)", Value::error(ErrorCode::Value)}, {"=LET(LE,5,LE:B(1))", Value::error(ErrorCode::Name)},
  };
  for (std::uint32_t row = 0; row < std::size(cases); ++row) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, row, 1U, cases[row].formula)));
  }

  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message() << " | " << bytes_or.error().context();
  auto read_or = read_xlsb(SpanOf(bytes_or.value()));
  ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message() << " | " << read_or.error().context();
  Workbook& back = read_or.value().workbook;
  ASSERT_TRUE(static_cast<bool>(back.recalc(eval::default_registry())));

  for (std::uint32_t row = 0; row < std::size(cases); ++row) {
    const Cell* c = back.sheet(0).cell_at(row, 1U);
    ASSERT_NE(c, nullptr) << cases[row].formula;
    EXPECT_EQ(c->formula_text, cases[row].formula);
    EXPECT_EQ(c->cached_value, cases[row].want) << cases[row].formula;
  }
}

TEST(XlsbWriter, NameSpelledInAnotherCaseReusesTheDefinedNameRecord) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("Sheet1"));
  sheet.set_cell_value(0, 0, Value::number(5.0));
  wb.set_defined_names({DefinedName{"Äpfel", "Sheet1!$A$1", -1, false, ""}});
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 1U, "=äPFEL*2")));

  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message() << " | " << bytes_or.error().context();
  auto read_or = read_xlsb(SpanOf(bytes_or.value()));
  ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message() << " | " << read_or.error().context();
  Workbook& back = read_or.value().workbook;
  ASSERT_EQ(back.defined_names().size(), 1U);
  EXPECT_EQ(back.defined_names()[0].name, "Äpfel");
  ASSERT_TRUE(static_cast<bool>(back.recalc(eval::default_registry())));
  const Cell* c = back.sheet(0).cell_at(0, 1U);
  ASSERT_NE(c, nullptr);
  EXPECT_EQ(c->formula_text, "=Äpfel*2");
  EXPECT_EQ(c->cached_value, Value::number(10.0));
}

TEST(XlsbWriter, DefinedNameWithFutureFunctionRoundTrips) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Data");
  wb.set_defined_names({DefinedName{"Joined", "TEXTJOIN(\",\",TRUE,A1:A2)", -1, false, ""}});

  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message() << " | " << bytes_or.error().context();

  auto read_or = read_xlsb(SpanOf(bytes_or.value()));
  ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message() << " | " << read_or.error().context();
  ASSERT_EQ(read_or.value().workbook.defined_names().size(), 1U);
  EXPECT_EQ(read_or.value().workbook.defined_names()[0].name, "Joined");
  // Read back in formula-bar spelling, as the OOXML reader does.
  EXPECT_EQ(read_or.value().workbook.defined_names()[0].formula, "TEXTJOIN(\",\",TRUE,A1:A2)");
}

// True when `haystack` contains `needle` encoded the way `BrtName`
// stores a name: UTF-16LE, no BOM. Excel names are ASCII, so each byte
// is followed by a zero byte.
bool ContainsUtf16Le(const std::vector<std::uint8_t>& haystack, std::string_view needle) {
  std::vector<std::uint8_t> wide;
  wide.reserve(needle.size() * 2U);
  for (const char c : needle) {
    wide.push_back(static_cast<std::uint8_t>(c));
    wide.push_back(0U);
  }
  return std::search(haystack.begin(), haystack.end(), wide.begin(), wide.end()) != haystack.end();
}

TEST(XlsbWriter, FutureFunctionCallRegistersHiddenName) {
  Workbook wb = Workbook::create_empty();
  Sheet& s = wb.sheet(wb.add_sheet("F"));
  s.set_cell_formula(0U, 0U, "=XLOOKUP(\"k\",A1:A3,B1:B3)");

  auto write_or = write_xlsb_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(write_or)) << write_or.error().message() << " | " << write_or.error().context();
  EXPECT_EQ(write_or.value().diagnostics.downgraded_formula_count, 0U);
  ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(write_or.value().bytes))));
  auto workbook_or = zip.read_entry("xl/workbook.bin");
  ASSERT_TRUE(static_cast<bool>(workbook_or));
  EXPECT_TRUE(ContainsUtf16Le(workbook_or.value(), "_xlfn.XLOOKUP"));
}

// On Excel 365: it stores a cached #SPILL! or #CALC! as #VALUE! (the real
// error lives in the rich value the cell's `BrtValueMeta` names; a cell with
// no recorded detail is the plain #VALUE!) and #GETTING_DATA as #N/A. A newer
// error byte in a cell made Excel refuse the whole file.
TEST(XlsbWriter, NewerErrorsAreStoredAsTheirLegacyFallback) {
  Workbook wb = Workbook::create_empty();
  Sheet& s = wb.sheet(wb.add_sheet("E"));
  const ErrorCode errors[] = {ErrorCode::Spill, ErrorCode::Calc, ErrorCode::GettingData, ErrorCode::Div0};
  const ErrorCode stored[] = {ErrorCode::Value, ErrorCode::Value, ErrorCode::NA, ErrorCode::Div0};
  for (std::uint32_t row = 0; row < std::size(errors); ++row) {
    s.set_cell_formula(row, 0U, "=1/0");
    s.set_cell_cached_value(row, 0U, Value::error(errors[row]));
    s.set_cell_value(row, 1U, Value::error(errors[row]));
  }

  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message() << " | " << bytes_or.error().context();
  auto read_or = read_xlsb(SpanOf(bytes_or.value()));
  ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message() << " | " << read_or.error().context();
  const Sheet& back = read_or.value().workbook.sheet(0);
  for (std::uint32_t row = 0; row < std::size(errors); ++row) {
    for (std::uint32_t col = 0; col < 2U; ++col) {
      const Cell* c = back.cell_at(row, col);
      ASSERT_NE(c, nullptr);
      const Value& v = c->cached_value;
      EXPECT_EQ(v, Value::error(stored[row])) << "row " << row << " col " << col;
    }
  }
}

// On Excel 365: it keeps `_xlfn.` on a name it
// does not know, in the formula bar and in the file.
TEST(XlsbWriter, UnknownPrefixedNameKeepsItsPrefix) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0U, 0U, "=_xlfn.FOOBAR(1)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 1U, 0U, "=_xlfn.XLOOKUP(1,B1:B2,C1:C2)")));
  EXPECT_EQ(wb.sheet(0).cell_at(0U, 0U)->formula_text, "=_xlfn.FOOBAR(1)");
  EXPECT_EQ(wb.sheet(0).cell_at(1U, 0U)->formula_text, "=XLOOKUP(1,B1:B2,C1:C2)");

  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message() << " | " << bytes_or.error().context();
  // `_xlfn.FOOBAR` is a plain undefined-name stub (flags 0, empty body), and
  // only a function Excel knows gets the hidden future-function record.
  ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(bytes_or.value()))));
  auto wb_bin_or = zip.read_entry("xl/workbook.bin");
  ASSERT_TRUE(static_cast<bool>(wb_bin_or));
  EXPECT_EQ(FindNameRecordPrefix(wb_bin_or.value(), "_xlfn.FOOBAR"),
            (std::vector<std::uint8_t>{0x00, 0x00, 0x00, 0x00, 0x00, 0xFF, 0xFF, 0xFF, 0xFF}));
  EXPECT_TRUE(FindNameRgce(wb_bin_or.value(), "_xlfn.FOOBAR").empty());
  EXPECT_EQ(FindNameRecordPrefix(wb_bin_or.value(), "_xlfn.XLOOKUP"),
            (std::vector<std::uint8_t>{0x0B, 0x00, 0x02, 0x00, 0x00, 0xFF, 0xFF, 0xFF, 0xFF}));

  auto read_or = read_xlsb(SpanOf(bytes_or.value()));
  ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message() << " | " << read_or.error().context();
  const Sheet& back = read_or.value().workbook.sheet(0);
  EXPECT_EQ(back.cell_at(0U, 0U)->formula_text, "=_xlfn.FOOBAR(1)");
  EXPECT_EQ(back.cell_at(1U, 0U)->formula_text, "=XLOOKUP(1,B1:B2,C1:C2)");
}

// A loaded formula keeps the meaning its file gives it. With no dynamic-array
// mark (`cm` / `BrtCellMeta`), a fixed-size CSE block and an
// implicit-intersection =SUM(A1:A2*2) are not dynamic-array formulas, and a
// save through either container keeps them so: the block its array range,
// neither of them a mark. A formula entered through `Workbook` is marked and
// keeps the mark across both containers.
TEST(XlsbWriter, LegacyFormulasKeepTheirMeaningAcrossContainers) {
  Workbook wb = Workbook::create_empty();
  Sheet& s = wb.sheet(wb.add_sheet("Sheet1"));
  s.set_cell_value(0U, 0U, Value::number(1.0));
  s.set_cell_value(1U, 0U, Value::number(2.0));
  s.set_cell_formula(0U, 2U, "=A1:A2*2");
  ASSERT_TRUE(s.commit_spill(0U, 2U, 2U, 1U, {Value::number(2.0), Value::number(4.0)}));
  s.set_cell_formula(0U, 4U, "=SUM(A1:A2*2)");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0U, 5U, "=SUM(A1:A2*2)")));

  auto check = [](const Workbook& back, const char* label) {
    const Sheet& sheet = back.sheet(0);
    EXPECT_FALSE(sheet.cell_at(0U, 2U)->dynamic_array) << label;
    const SpillRegion* block = sheet.spill_region_at_anchor(0U, 2U);
    ASSERT_NE(block, nullptr) << label;
    EXPECT_EQ(block->rows, 2U) << label;
    EXPECT_FALSE(sheet.cell_at(0U, 4U)->dynamic_array) << label;
    EXPECT_TRUE(sheet.cell_at(0U, 5U)->dynamic_array) << label;
  };

  auto xlsx_or = write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(xlsx_or)) << xlsx_or.error().message();
  ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(xlsx_or.value()))));
  auto sheet_or = zip.read_entry("xl/worksheets/sheet1.xml");
  ASSERT_TRUE(static_cast<bool>(sheet_or));
  const std::string sheet_xml(sheet_or.value().begin(), sheet_or.value().end());
  EXPECT_NE(sheet_xml.find("<c r=\"C1\"><f t=\"array\" ref=\"C1:C2\">"), std::string::npos) << sheet_xml;
  EXPECT_NE(sheet_xml.find("<c r=\"E1\"><f>SUM(A1:A2*2)</f>"), std::string::npos) << sheet_xml;
  EXPECT_NE(sheet_xml.find("<c r=\"F1\" cm=\"1\"><f t=\"array\" aca=\"1\" ref=\"F1\""), std::string::npos) << sheet_xml;
  auto from_xlsx = read_ooxml(SpanOf(xlsx_or.value()));
  ASSERT_TRUE(static_cast<bool>(from_xlsx)) << from_xlsx.error().message();
  check(from_xlsx.value().workbook, "xlsx");

  auto xlsb_or = write_xlsb(from_xlsx.value().workbook);
  ASSERT_TRUE(static_cast<bool>(xlsb_or)) << xlsb_or.error().message();
  auto from_xlsb = read_xlsb(SpanOf(xlsb_or.value()));
  ASSERT_TRUE(static_cast<bool>(from_xlsb)) << from_xlsb.error().message();
  check(from_xlsb.value().workbook, "xlsb");
}

TEST(XlsbWriter, CubeFunctionsEncodeWithTheirFunctionIds) {
  // Excel 365 saves `CUBEVALUE("c","m")` as two strings and
  // `PtgFuncVar(2, 380)`, not through a hidden `_xlfn.` name.
  Workbook wb = Workbook::create_empty();
  Sheet& s = wb.sheet(wb.add_sheet("F"));
  s.set_cell_formula(0U, 0U, "=CUBEVALUE(\"c\",\"m\")");

  auto write_or = write_xlsb_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(write_or)) << write_or.error().message() << " | " << write_or.error().context();
  EXPECT_EQ(write_or.value().diagnostics.downgraded_formula_count, 0U);
  ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(write_or.value().bytes))));
  auto workbook_or = zip.read_entry("xl/workbook.bin");
  ASSERT_TRUE(static_cast<bool>(workbook_or));
  EXPECT_FALSE(ContainsUtf16Le(workbook_or.value(), "CUBEVALUE"));

  auto read_or = read_xlsb(SpanOf(write_or.value().bytes));
  ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message() << " | " << read_or.error().context();
  const Cell* cell = read_or.value().workbook.sheet(0).cell_at(0U, 0U);
  ASSERT_NE(cell, nullptr);
  EXPECT_EQ(cell->formula_text, "=CUBEVALUE(\"c\",\"m\")");
}

TEST(XlsbWriter, UndefinedNameCallIsStoredAgainstAWorkbookStub) {
  // On Excel 365: a lone `NOSUCH(1)` is
  // `PtgName` + the argument + `PtgFuncVar(255)`, the name an empty,
  // visible, workbook-scoped BrtName.
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0U, 0U, "=NOSUCH(1)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 1U, 0U, "=NOSUCHREF")));

  auto write_or = write_xlsb_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(write_or)) << write_or.error().message() << " | " << write_or.error().context();
  EXPECT_EQ(write_or.value().diagnostics.downgraded_formula_count, 0U);
  ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(write_or.value().bytes))));
  auto workbook_or = zip.read_entry("xl/workbook.bin");
  ASSERT_TRUE(static_cast<bool>(workbook_or));
  EXPECT_EQ(FindNameRecordPrefix(workbook_or.value(), "NOSUCH"),
            (std::vector<std::uint8_t>{0x00, 0x00, 0x00, 0x00, 0x00, 0xFF, 0xFF, 0xFF, 0xFF}));

  auto read_or = read_xlsb(SpanOf(write_or.value().bytes));
  ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message() << " | " << read_or.error().context();
  Workbook& back = read_or.value().workbook;
  ASSERT_TRUE(static_cast<bool>(back.recalc(eval::default_registry())));
  for (std::uint32_t row = 0; row < 2U; ++row) {
    const Cell* cell = back.sheet(0).cell_at(row, 0U);
    ASSERT_NE(cell, nullptr);
    EXPECT_EQ(cell->formula_text, row == 0U ? "=NOSUCH(1)" : "=NOSUCHREF");
    EXPECT_EQ(cell->cached_value, Value::error(ErrorCode::Name));
  }
}

TEST(XlsbWriter, ModelHoldingJisSavesTheSpellingItHolds) {
  // `JIS` has no function id (the ja-JP spelling of `DBCS` is respelled at
  // entry), so a model holding it saves the call by name, without degrading,
  // and reads back as an unmarked user call; `DBCS` keeps id 215.
  Workbook wb = Workbook::create_empty();
  Sheet& s = wb.sheet(wb.add_sheet("F"));
  s.set_cell_formula(0U, 0U, "=JIS(\"ABC\")");
  s.set_cell_formula(1U, 0U, "=DBCS(\"ABC\")");

  auto write_or = write_xlsb_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(write_or)) << write_or.error().message() << " | " << write_or.error().context();
  EXPECT_EQ(write_or.value().diagnostics.downgraded_formula_count, 0U);

  auto read_or = read_xlsb(SpanOf(write_or.value().bytes));
  ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message() << " | " << read_or.error().context();
  const Sheet& rt = read_or.value().workbook.sheet(0);
  const Cell* from_jis = rt.cell_at(0U, 0U);
  ASSERT_NE(from_jis, nullptr);
  EXPECT_EQ(from_jis->formula_text, "=@JIS(\"ABC\")");
  const Cell* from_dbcs = rt.cell_at(1U, 0U);
  ASSERT_NE(from_dbcs, nullptr);
  EXPECT_EQ(from_dbcs->formula_text, "=DBCS(\"ABC\")");
}

TEST(XlsbWriter, HarvestedFuncIdCallsRoundTripWithIdenticalFormulaText) {
  // The ids for these callees were decoded from an Excel-produced
  // workbook (`tests/fixtures/excel/xlsb_func_ids.xlsb`). Each spells a
  // different encoding decision the table drives: a fixed-arity
  // `PtgFunc` (MROUND), a `PtgFuncVar` at its minimum and its maximum
  // arity (WEEKNUM), and an open-ended variadic (GCD). None may degrade
  // to a cached literal, and every formula must come back byte-identical.
  constexpr std::uint32_t kFormulaCount = 5U;
  const char* kFormulas[kFormulaCount] = {
      "=MROUND(17,5)", "=WEEKNUM(43922)", "=WEEKNUM(43922,1)", "=GCD(24,36,60)", "=YEARFRAC(43831,44197,0)",
  };
  Workbook wb = Workbook::create_empty();
  Sheet& s = wb.sheet(wb.add_sheet("F"));
  for (std::uint32_t i = 0; i < kFormulaCount; ++i) {
    s.set_cell_formula(i, 0U, kFormulas[i]);
  }

  auto write_or = write_xlsb_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(write_or)) << write_or.error().message() << " | " << write_or.error().context();
  EXPECT_EQ(write_or.value().diagnostics.downgraded_formula_count, 0U);

  auto read_or = read_xlsb(SpanOf(write_or.value().bytes));
  ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message() << " | " << read_or.error().context();
  const Sheet& rt = read_or.value().workbook.sheet(0);
  for (std::uint32_t i = 0; i < kFormulaCount; ++i) {
    const Cell* cell = rt.cell_at(i, 0U);
    ASSERT_NE(cell, nullptr) << kFormulas[i];
    EXPECT_EQ(cell->formula_text, kFormulas[i]);
  }
}

TEST(XlsbWriter, UnencodableFormulaDowngradesToCachedLiteralAndReportsIt) {
  // A structured reference to a table the workbook lacks (`T[C]`) has no
  // Ptg lowering. A single unsupported formula must not make the
  // whole workbook unsaveable: it degrades to its cached literal and the
  // explicit result count records the loss.
  Workbook wb = Workbook::create_empty();
  Sheet& s = wb.sheet(wb.add_sheet("F"));
  s.set_cell_formula(0U, 0U, "=T[C]");
  s.set_cell_cached_value(0U, 0U, Value::number(42.0));

  auto write_or = write_xlsb_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(write_or)) << write_or.error().message() << " | " << write_or.error().context();
  EXPECT_EQ(write_or.value().diagnostics.downgraded_formula_count, 1U);
  auto read_or = read_xlsb(SpanOf(write_or.value().bytes));
  ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message() << " | " << read_or.error().context();
  const Cell* cell = read_or.value().workbook.sheet(0).cell_at(0U, 0U);
  ASSERT_NE(cell, nullptr);
  EXPECT_TRUE(cell->formula_text.empty());
  ASSERT_TRUE(cell->cached_value.is_number());
  EXPECT_EQ(cell->cached_value.as_number(), 42.0);
}

TEST(XlsbWriter, UnencodableSpillFormulaDowngradesAnchorWithoutPhantoms) {
  Workbook wb = Workbook::create_empty();
  Sheet& s = wb.sheet(wb.add_sheet("F"));
  s.set_cell_formula(0U, 0U, "=T[C]");
  ASSERT_TRUE(s.commit_spill(0U, 0U, 1U, 2U, {Value::number(11.0), Value::number(12.0)}));

  auto write_or = write_xlsb_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(write_or)) << write_or.error().message() << " | " << write_or.error().context();
  EXPECT_EQ(write_or.value().diagnostics.downgraded_formula_count, 1U);
  auto read_or = read_xlsb(SpanOf(write_or.value().bytes));
  ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message() << " | " << read_or.error().context();
  const Sheet& rt = read_or.value().workbook.sheet(0);
  const Cell* anchor = rt.cell_at(0U, 0U);
  ASSERT_NE(anchor, nullptr);
  EXPECT_TRUE(anchor->formula_text.empty());
  ASSERT_TRUE(anchor->cached_value.is_number());
  EXPECT_EQ(anchor->cached_value.as_number(), 11.0);
  EXPECT_EQ(rt.cell_at(0U, 1U), nullptr);
}

TEST(XlsbWriter, GeneratedPartsBeatPassthroughOnCollision) {
  // Passthrough trying to ride on the writer's reserved
  // `xl/workbook.bin` path: must be dropped (writer logs a warning,
  // not asserted here), and the round-trip must still succeed.
  Workbook wb = Workbook::create_empty();
  Sheet& s = wb.sheet(wb.add_sheet("S1"));
  s.set_cell_value(0U, 0U, Value::number(1.0));

  std::vector<PassthroughPart> parts;
  PassthroughPart bogus_workbook;
  bogus_workbook.path = "xl/workbook.bin";
  bogus_workbook.content_type = "application/vnd.ms-excel.sheet.binary.macroEnabled.main";
  bogus_workbook.bytes = {0xDE, 0xAD, 0xBE, 0xEF};  // garbage — would break the package if it survived
  parts.push_back(std::move(bogus_workbook));
  wb.set_passthrough_parts(std::move(parts));

  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or));

  auto read_or = read_xlsb(SpanOf(bytes_or.value()));
  ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message() << " | " << read_or.error().context();
  // Workbook is intact: we got our sheet back.
  ASSERT_EQ(read_or.value().workbook.sheet_count(), 1U);
  EXPECT_EQ(read_or.value().workbook.sheet(0).name(), "S1");
}
TEST(XlsbWriter, WholeColumnFormulaSavesWithoutDowngrade) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("Ranges"));
  sheet.set_cell_formula(0U, 0U, "=SUM(A:A)");

  auto write_or = write_xlsb_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(write_or)) << write_or.error().message() << " | " << write_or.error().context();
  EXPECT_EQ(write_or.value().diagnostics.downgraded_formula_count, 0U);
  auto read_or = read_xlsb(SpanOf(write_or.value().bytes));
  ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message() << " | " << read_or.error().context();
  const Cell* cell = read_or.value().workbook.sheet(0).cell_at(0U, 0U);
  ASSERT_NE(cell, nullptr);
  EXPECT_EQ(cell->formula_text, "=SUM(A:A)");
}

namespace {

// One `BrtExternSheet` entry as written: iSupBook, itabFirst, itabLast.
struct WrittenXti {
  std::uint32_t book = 0;
  std::uint32_t first = 0;
  std::uint32_t last = 0;
};

// Returns the entries of `xl/workbook.bin`'s `BrtExternSheet`, or an empty
// vector when the record is missing or truncated.
std::vector<WrittenXti> FindExternSheet(const std::vector<std::uint8_t>& workbook_bin) {
  ByteSpan cursor = SpanOf(workbook_bin);
  while (cursor.size > 0U) {
    auto record_or = read_record(cursor);
    if (!record_or) {
      return {};
    }
    if (record_or.value().type != static_cast<std::uint16_t>(XlsbRecordType::BrtExternSheet)) {
      continue;
    }
    ByteSpan p = record_or.value().payload;
    auto count_or = read_u32(p);
    if (!count_or) {
      return {};
    }
    std::vector<WrittenXti> out;
    for (std::uint32_t i = 0; i < count_or.value(); ++i) {
      auto book_or = read_u32(p);
      auto first_or = read_u32(p);
      auto last_or = read_u32(p);
      if (!book_or || !first_or || !last_or) {
        return {};
      }
      out.push_back(WrittenXti{book_or.value(), first_or.value(), last_or.value()});
    }
    return out;
  }
  return {};
}

std::uint16_t U16At(const std::vector<std::uint8_t>& bytes, std::size_t at) {
  return static_cast<std::uint16_t>(bytes[at] | (bytes[at + 1U] << 8U));
}

std::uint32_t U32At(const std::vector<std::uint8_t>& bytes, std::size_t at) {
  return static_cast<std::uint32_t>(bytes[at]) | (static_cast<std::uint32_t>(bytes[at + 1U]) << 8U) |
         (static_cast<std::uint32_t>(bytes[at + 2U]) << 16U) | (static_cast<std::uint32_t>(bytes[at + 3U]) << 24U);
}

// The XTI the ixti at `rgce[at]` names, or {~0, ~0, ~0} when out of range.
WrittenXti XtiAt(const std::vector<WrittenXti>& xti, const std::vector<std::uint8_t>& rgce, std::size_t at) {
  const std::uint16_t ixti = U16At(rgce, at);
  return ixti < xti.size() ? xti[ixti] : WrittenXti{0xFFFFFFFFU, 0xFFFFFFFFU, 0xFFFFFFFFU};
}

constexpr std::uint8_t kClassStrip = 0x9FU;  // clears the two class bits of a Ptg byte

}  // namespace

TEST(XlsbWriter, SitedRefErrorsUseTheirSheetsXti) {
  Workbook wb = Workbook::create_empty();
  const std::size_t first = wb.add_sheet("Sheet1");
  wb.add_sheet("Sheet2");
  wb.add_sheet("Sheet3");
  Sheet& sheet1 = wb.sheet(first);
  sheet1.set_cell_formula(0U, 0U, "=Sheet3!#REF!*2");   // A1
  sheet1.set_cell_formula(0U, 1U, "=#REF!A1");          // B1
  sheet1.set_cell_formula(0U, 2U, "=SUM(#REF!A1:B2)");  // C1
  sheet1.set_cell_formula(0U, 3U, "=SUM(#REF!A:A)");    // D1
  sheet1.set_cell_formula(0U, 4U, "=#REF!#REF!");       // E1
  sheet1.set_cell_formula(0U, 5U, "=Nope!#REF!");       // F1
  sheet1.set_cell_formula(0U, 6U, "=#REF!");            // G1

  auto write_or = write_xlsb_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(write_or)) << write_or.error().message() << " | " << write_or.error().context();
  EXPECT_EQ(write_or.value().diagnostics.downgraded_formula_count, 0U);
  ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(write_or.value().bytes))));
  auto sheet_or = zip.read_entry("xl/worksheets/sheet1.bin");
  ASSERT_TRUE(static_cast<bool>(sheet_or));
  auto wb_bin_or = zip.read_entry("xl/workbook.bin");
  ASSERT_TRUE(static_cast<bool>(wb_bin_or));
  const std::vector<WrittenXti> xti = FindExternSheet(wb_bin_or.value());

  // Sheet3!#REF!: PtgRefErr3d through Sheet3's XTI, zero location.
  const std::vector<std::uint8_t> qualified = FindFmlaNumRgce(sheet_or.value(), 0U);
  ASSERT_GE(qualified.size(), 9U);
  EXPECT_EQ(qualified[0] & kClassStrip, 0x3CU & kClassStrip);
  const WrittenXti sheet3 = XtiAt(xti, qualified, 1U);
  EXPECT_EQ(sheet3.book, 0U);
  EXPECT_EQ(sheet3.first, 2U);
  EXPECT_EQ(sheet3.last, 2U);
  EXPECT_EQ(U32At(qualified, 3U), 0U);
  EXPECT_EQ(U16At(qualified, 7U), 0U);

  // #REF!A1: PtgRef3d through the deleted-sheet XTI {0, -1, -1}.
  const std::vector<std::uint8_t> cell = FindFmlaNumRgce(sheet_or.value(), 1U);
  ASSERT_GE(cell.size(), 9U);
  EXPECT_EQ(cell[0] & kClassStrip, 0x3AU & kClassStrip);
  const WrittenXti dead = XtiAt(xti, cell, 1U);
  EXPECT_EQ(dead.book, 0U);
  EXPECT_EQ(dead.first, 0xFFFFFFFFU);
  EXPECT_EQ(dead.last, 0xFFFFFFFFU);
  EXPECT_EQ(U32At(cell, 3U), 0U);            // row 1
  EXPECT_EQ(U16At(cell, 7U) & 0x3FFFU, 0U);  // column A

  // SUM(#REF!A1:B2): PtgArea3d through the same XTI.
  const std::vector<std::uint8_t> area = FindFmlaNumRgce(sheet_or.value(), 2U);
  ASSERT_GE(area.size(), 15U);
  EXPECT_EQ(area[0] & kClassStrip, 0x3BU & kClassStrip);
  EXPECT_EQ(U16At(area, 1U), U16At(cell, 1U));
  EXPECT_EQ(U32At(area, 3U), 0U);
  EXPECT_EQ(U32At(area, 7U), 1U);
  EXPECT_EQ(U16At(area, 11U) & 0x3FFFU, 0U);
  EXPECT_EQ(U16At(area, 13U) & 0x3FFFU, 1U);

  // SUM(#REF!A:A): PtgArea3d over every row.
  const std::vector<std::uint8_t> column = FindFmlaNumRgce(sheet_or.value(), 3U);
  ASSERT_GE(column.size(), 15U);
  EXPECT_EQ(column[0] & kClassStrip, 0x3BU & kClassStrip);
  EXPECT_EQ(U16At(column, 1U), U16At(cell, 1U));
  EXPECT_EQ(U32At(column, 3U), 0U);
  EXPECT_EQ(U32At(column, 7U), 1048575U);
  EXPECT_EQ(U16At(column, 11U) & 0x3FFFU, 0U);
  EXPECT_EQ(U16At(column, 13U) & 0x3FFFU, 0U);

  // #REF!#REF!: PtgRefErr3d through the deleted-sheet XTI.
  const std::vector<std::uint8_t> no_address = FindFmlaNumRgce(sheet_or.value(), 4U);
  ASSERT_GE(no_address.size(), 9U);
  EXPECT_EQ(no_address[0] & kClassStrip, 0x3CU & kClassStrip);
  EXPECT_EQ(U16At(no_address, 1U), U16At(cell, 1U));
  EXPECT_EQ(U32At(no_address, 3U), 0U);
  EXPECT_EQ(U16At(no_address, 7U), 0U);

  // A sheet the workbook lacks, and an unsited #REF!: PtgRefErr.
  const std::vector<std::uint8_t> missing = FindFmlaNumRgce(sheet_or.value(), 5U);
  ASSERT_FALSE(missing.empty());
  EXPECT_EQ(missing[0] & kClassStrip, 0x2AU & kClassStrip);
  const std::vector<std::uint8_t> bare = FindFmlaNumRgce(sheet_or.value(), 6U);
  ASSERT_FALSE(bare.empty());
  EXPECT_EQ(bare[0] & kClassStrip, 0x2AU & kClassStrip);
}

TEST(XlsbWriter, DeletedSheetXtiStaysDistinctFromTheBookScopeXti) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet1 = wb.sheet(wb.add_sheet("Sheet1"));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("G", "5")));
  sheet1.set_cell_formula(0U, 0U, "=[0]!G");    // A1
  sheet1.set_cell_formula(0U, 1U, "=#REF!A1");  // B1

  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message() << " | " << bytes_or.error().context();
  ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(bytes_or.value()))));
  auto wb_bin_or = zip.read_entry("xl/workbook.bin");
  ASSERT_TRUE(static_cast<bool>(wb_bin_or));
  const std::vector<WrittenXti> xti = FindExternSheet(wb_bin_or.value());
  const auto has = [&xti](std::uint32_t itab) {
    return std::any_of(xti.begin(), xti.end(),
                       [itab](const WrittenXti& e) { return e.book == 0U && e.first == itab && e.last == itab; });
  };
  EXPECT_TRUE(has(0xFFFFFFFEU));
  EXPECT_TRUE(has(0xFFFFFFFFU));
}

TEST(XlsbWriter, SpillOfAnotherSheetsAnchorRegistersItsXti) {
  Workbook wb = Workbook::create_empty();
  const std::size_t first = wb.add_sheet("Sheet1");
  wb.add_sheet("Sheet2");
  wb.add_sheet("Sheet3");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(first, 0U, 0U, "=Sheet3!D5#")));

  auto write_or = write_xlsb_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(write_or)) << write_or.error().message() << " | " << write_or.error().context();
  EXPECT_EQ(write_or.value().diagnostics.downgraded_formula_count, 0U);
  auto read_or = read_xlsb(SpanOf(write_or.value().bytes));
  ASSERT_TRUE(static_cast<bool>(read_or)) << read_or.error().message() << " | " << read_or.error().context();
  const Cell* cell = read_or.value().workbook.sheet(0).cell_at(0U, 0U);
  ASSERT_NE(cell, nullptr);
  EXPECT_EQ(cell->formula_text, "=Sheet3!D5#");
}

TEST(XlsbWriter, AFormulaQualifiedByNoSheetOfTheWorkbookSavesItsCachedValueOnly) {
  // The encoder has no token for a qualifier naming no sheet, so the XLSB cell keeps only its value; XLSX keeps the
  // text, which binds the qualifier to a path-missing external link when the saved book is loaded again.
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Host");
  wb.add_sheet("Data");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0U, 0U, "=Nope!A1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 1U, 0U, "=SUM(Data:Nope!A1)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 2U, 0U, "=Data!A1")));
  auto recalc_or = wb.recalc(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(recalc_or)) << recalc_or.error().message();

  auto xlsx_or = write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(xlsx_or)) << xlsx_or.error().message();
  auto from_xlsx = read_ooxml(SpanOf(xlsx_or.value()));
  ASSERT_TRUE(static_cast<bool>(from_xlsx)) << from_xlsx.error().message();
  const Sheet& via_xlsx = from_xlsx.value().workbook.sheet(0);
  EXPECT_EQ(via_xlsx.cell_at(0U, 0U)->formula_text, "=[Nope]Nope!A1");
  EXPECT_EQ(via_xlsx.cell_at(1U, 0U)->formula_text, "=SUM(Data:'[Nope]Nope'!A1)");

  auto write_or = write_xlsb_with_result(wb);
  ASSERT_TRUE(static_cast<bool>(write_or)) << write_or.error().message();
  EXPECT_EQ(write_or.value().diagnostics.downgraded_formula_count, 2U);
  auto from_xlsb = read_xlsb(SpanOf(write_or.value().bytes));
  ASSERT_TRUE(static_cast<bool>(from_xlsb)) << from_xlsb.error().message();
  const Sheet& via_xlsb = from_xlsb.value().workbook.sheet(0);
  EXPECT_TRUE(via_xlsb.cell_at(0U, 0U)->formula_text.empty());
  EXPECT_EQ(via_xlsb.cell_at(0U, 0U)->cached_value, Value::error(ErrorCode::Ref));
  EXPECT_TRUE(via_xlsb.cell_at(1U, 0U)->formula_text.empty());
  EXPECT_EQ(via_xlsb.cell_at(1U, 0U)->cached_value, Value::error(ErrorCode::Name));
  EXPECT_EQ(via_xlsb.cell_at(2U, 0U)->formula_text, "=Data!A1");
}

// The rgce of the formula anchored at (`row`, `col`): its `BrtArrFmla` body when it has one, else the cell's own.
std::vector<std::uint8_t> AnchoredRgce(const std::vector<std::uint8_t>& sheet_bytes, std::uint32_t row,
                                       std::uint32_t col) {
  std::vector<std::uint8_t> cell_rgce;
  std::uint32_t current_row = 0;
  ByteSpan cursor = SpanOf(sheet_bytes);
  while (cursor.size > 0U) {
    auto record_or = read_record(cursor);
    if (!record_or) {
      return {};
    }
    const std::uint16_t type = record_or.value().type;
    ByteSpan p = record_or.value().payload;
    auto first_or = read_u32(p);
    if (!first_or) {
      continue;
    }
    if (type == static_cast<std::uint16_t>(XlsbRecordType::BrtRowHdr)) {
      current_row = first_or.value();
      continue;
    }
    std::size_t skip = 0;
    if (type == static_cast<std::uint16_t>(XlsbRecordType::BrtArrFmla)) {
      (void)read_u32(p);  // rwLast
      auto col_first_or = read_u32(p);
      if (first_or.value() != row || !col_first_or || col_first_or.value() != col || p.size < 5U) {
        continue;
      }
      skip = 5U;  // colLast + flags
    } else if (type >= static_cast<std::uint16_t>(XlsbRecordType::BrtFmlaString) &&
               type <= static_cast<std::uint16_t>(XlsbRecordType::BrtFmlaError) && current_row == row &&
               first_or.value() == col && cell_rgce.empty()) {
      skip = 4U;  // iStyleRef + fPhShow
      if (type == static_cast<std::uint16_t>(XlsbRecordType::BrtFmlaString)) {
        skip +=
            4U + 2U * static_cast<std::size_t>(p.data[4] | (p.data[5] << 8) | (p.data[6] << 16) | (p.data[7] << 24));
      } else {
        skip += type == static_cast<std::uint16_t>(XlsbRecordType::BrtFmlaNum) ? 8U : 1U;
      }
      skip += 2U;  // grbitFlags
    } else {
      continue;
    }
    p.data += skip;
    p.size -= skip;
    auto cce_or = read_u32(p);
    if (!cce_or || cce_or.value() > p.size) {
      return {};
    }
    std::vector<std::uint8_t> rgce(p.data, p.data + cce_or.value());
    if (type == static_cast<std::uint16_t>(XlsbRecordType::BrtArrFmla)) {
      return rgce;
    }
    cell_rgce = std::move(rgce);
  }
  return cell_rgce;
}

// The class byte of the first call to function `tab` (`PtgFuncVar`; 255 for a hidden-name call) in `rgce`, or 0.
std::uint8_t CallClass(const std::vector<std::uint8_t>& rgce, std::uint32_t tab) {
  for (std::size_t i = 0; i + 3U < rgce.size(); ++i) {
    if ((rgce[i] & 0x1FU) == 0x02U && (rgce[i] & 0x60U) != 0U && rgce[i + 2U] == (tab & 0xFFU) &&
        rgce[i + 3U] == (tab >> 8U)) {
      return rgce[i];
    }
  }
  return 0U;
}

// DROP, TAKE and SINGLE are stored as hidden-name calls whose token takes reference class where the parameter takes
// a reference, whatever their argument, and value class at the root; a SINGLE there keeps its operand reference
// class. Each row is the class Excel 365 saved.
TEST(XlsbWriter, DropTakeAndSingleTakeTheirSlotsReferenceClass) {
  struct Case {
    std::uint32_t col;
    const char* formula;
    std::uint8_t call_class;
    std::uint8_t operand_class;  // the token after the callee name, 0 when not pinned
  };
  const Case cases[] = {
      {3U, "=SUM(DROP(A1:A3,1))", 0x22U, 0U},
      {5U, "=ROWS(TAKE(A1:A3,1))", 0x22U, 0U},
      {7U, "=AREAS(TAKE(A1:A3,1))", 0x22U, 0U},
      {9U, "=CELL(\"row\",DROP(A1:A3,1))", 0x22U, 0U},
      {11U, "=OFFSET(TAKE(A1:A3,1),0,0)", 0x22U, 0U},
      {13U, "=DROP(A1:A3,1):A5", 0x22U, 0U},
      {15U, "=A1:TAKE(A1:A3,-1)", 0x22U, 0U},
      {17U, "=DROP(A1:A3,1)", 0x42U, 0U},
      {19U, "=TAKE(A1:A3,1)", 0x42U, 0U},
      {21U, "=SUM(SINGLE(A1:A2))", 0x22U, 0x25U},
      {23U, "=ROWS(SINGLE(A1:A2))", 0x22U, 0x25U},
      {25U, "=ISREF(DROP(A1:A3,1))", 0x22U, 0U},
      {27U, "=SUM(TAKE({1;2;3},1))", 0x22U, 0U},
      {31U, "=SUM(SEQUENCE(2))", 0x62U, 0U},
  };
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  for (std::uint32_t r = 0; r < 5U; ++r) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, r, 0, Value::number(r + 1.0))));
  }
  for (const Case& c : cases) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 9U, c.col, c.formula))) << c.formula;
  }
  (void)wb.recalc(eval::default_registry());
  auto bytes_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes_or)) << bytes_or.error().message();
  ZipReader zip;
  ASSERT_TRUE(static_cast<bool>(zip.open(SpanOf(bytes_or.value()))));
  auto sheet_or = zip.read_entry("xl/worksheets/sheet1.bin");
  ASSERT_TRUE(static_cast<bool>(sheet_or));
  for (const Case& c : cases) {
    SCOPED_TRACE(c.formula);
    const std::vector<std::uint8_t> rgce = AnchoredRgce(sheet_or.value(), 9U, c.col);
    ASSERT_GT(rgce.size(), 5U);
    EXPECT_EQ(CallClass(rgce, 0xFFU), c.call_class);
    if (c.operand_class != 0U) {
      ASSERT_EQ(rgce[0], 0x23U);  // PtgName: the hidden callee
      EXPECT_EQ(rgce[5], c.operand_class);
    }
  }
}

// A defined name whose formula computes a value or calls a built-in, even one returning a reference, is taken element
// by element at a reference parameter (T, N, AREAS), so the formula is a dynamic-array one; a name whose formula is a
// plain reference or a constant is not. Other parameters are unaffected. The
// reference-returning built-ins keep reference class over an array literal at SUM. Each row is as Excel 365 saved it.
TEST(XlsbWriter, ComputedNamesAtReferenceParametersTakeCmAsExcel) {
  struct Case {
    const char* formula;
    bool cm;
    std::uint32_t tab;  // the call whose .xlsb class is pinned at 0x22; 0 when none
  };
  const Case cases[] = {
      {"=T(nmLam)", true, 0U},
      {"=N(nmLam)", true, 0U},
      {"=AREAS(nmLam)", true, 0U},
      {"=ROWS(nmLam)", false, 0U},
      {"=TYPE(nmLam)", true, 0U},
      {"=ABS(nmLam)", true, 0U},
      {"=SUM(nmLam)", false, 0U},
      {"=nmLam", true, 0U},
      {"=T(nmSeq)", true, 0U},
      {"=N(nmSeq)", true, 0U},
      {"=AREAS(nmSeq)", true, 0U},
      {"=ROWS(nmSeq)", false, 0U},
      {"=TYPE(nmSeq)", true, 0U},
      {"=ABS(nmSeq)", true, 0U},
      {"=SUM(nmSeq)", false, 0U},
      {"=nmSeq", true, 0U},
      {"=T(nmCalc)", true, 0U},
      {"=N(nmCalc)", true, 0U},
      {"=AREAS(nmCalc)", true, 0U},
      {"=ROWS(nmCalc)", false, 0U},
      {"=TYPE(nmCalc)", true, 0U},
      {"=ABS(nmCalc)", true, 0U},
      {"=SUM(nmCalc)", false, 0U},
      {"=nmCalc", true, 0U},
      {"=T(nmLet)", true, 0U},
      {"=N(nmLet)", true, 0U},
      {"=AREAS(nmLet)", true, 0U},
      {"=ROWS(nmLet)", false, 0U},
      {"=TYPE(nmLet)", true, 0U},
      {"=ABS(nmLet)", true, 0U},
      {"=SUM(nmLet)", false, 0U},
      {"=nmLet", true, 0U},
      {"=T(nmArr)", true, 0U},
      {"=N(nmArr)", true, 0U},
      {"=AREAS(nmArr)", true, 0U},
      {"=ROWS(nmArr)", false, 0U},
      {"=TYPE(nmArr)", true, 0U},
      {"=ABS(nmArr)", true, 0U},
      {"=SUM(nmArr)", false, 0U},
      {"=nmArr", true, 0U},
      {"=T(nmRef)", false, 0U},
      {"=N(nmRef)", false, 0U},
      {"=AREAS(nmRef)", false, 0U},
      {"=ROWS(nmRef)", false, 0U},
      {"=TYPE(nmRef)", true, 0U},
      {"=ABS(nmRef)", true, 0U},
      {"=SUM(nmRef)", false, 0U},
      {"=nmRef", true, 0U},
      {"=T(nmOne)", false, 0U},
      {"=N(nmOne)", false, 0U},
      {"=AREAS(nmOne)", false, 0U},
      {"=ROWS(nmOne)", false, 0U},
      {"=TYPE(nmOne)", false, 0U},
      {"=ABS(nmOne)", false, 0U},
      {"=SUM(nmOne)", false, 0U},
      {"=nmOne", false, 0U},
      {"=T(nmIdx)", true, 0U},
      {"=N(nmIdx)", true, 0U},
      {"=AREAS(nmIdx)", true, 0U},
      {"=ROWS(nmIdx)", false, 0U},
      {"=TYPE(nmIdx)", true, 0U},
      {"=ABS(nmIdx)", true, 0U},
      {"=SUM(nmIdx)", false, 0U},
      {"=nmIdx", true, 0U},
      {"=T(nmOff)", true, 0U},
      {"=N(nmOff)", true, 0U},
      {"=AREAS(nmOff)", true, 0U},
      {"=ROWS(nmOff)", false, 0U},
      {"=TYPE(nmOff)", true, 0U},
      {"=ABS(nmOff)", true, 0U},
      {"=SUM(nmOff)", false, 0U},
      {"=nmOff", true, 0U},
      {"=T(nmIf)", true, 0U},
      {"=N(nmIf)", true, 0U},
      {"=AREAS(nmIf)", true, 0U},
      {"=ROWS(nmIf)", false, 0U},
      {"=TYPE(nmIf)", true, 0U},
      {"=ABS(nmIf)", true, 0U},
      {"=SUM(nmIf)", false, 0U},
      {"=nmIf", true, 0U},
      {"=COLUMN(nmLam)", true, 0U},
      {"=ISREF(nmLam)", false, 0U},
      {"=CELL(\"row\",nmLam)", true, 0U},
      {"=OFFSET(nmLam,0,0)", true, 0U},
      {"=nmLam(1)", true, 0U},
      {"=SUM(INDEX({1;2},1))", false, 29U},
      {"=SUM(CHOOSE(1,{1;2}))", false, 100U},
      {"=SUM(IF(TRUE,{1;2}))", false, 1U},
      {"=SUM(IFS(TRUE,{1;2}))", false, 255U},
      {"=SUM(SWITCH(1,1,{1;2}))", false, 255U},
      {"=SUM(XLOOKUP(1,{1;2},{3;4}))", false, 255U},
      {"=SUM(TRIMRANGE({1;2}))", false, 255U},
  };
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 0, 0, Value::number(1.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 1, 0, Value::number(2.0))));
  for (const auto& [name, body] :
       {std::pair{"nmLam", "LAMBDA(x,x)"}, std::pair{"nmSeq", "SEQUENCE(2)"}, std::pair{"nmCalc", "1+1"},
        std::pair{"nmLet", "LET(a,1,a)"}, std::pair{"nmArr", "{1;2}"}, std::pair{"nmRef", "Sheet1!$A$1:$A$2"},
        std::pair{"nmOne", "1"}, std::pair{"nmIdx", "INDEX(Sheet1!$A$1:$A$2,1)"},
        std::pair{"nmOff", "OFFSET(Sheet1!$A$1,0,0,2)"}, std::pair{"nmIf", "IF(TRUE,Sheet1!$A$1:$A$2)"}}) {
    ASSERT_TRUE(static_cast<bool>(wb.set_defined_name_scoped(name, body, -1))) << name;
  }
  std::uint32_t row = 9;
  for (const Case& c : cases) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, row, 4U, c.formula))) << c.formula;
    row += 4U;
  }
  (void)wb.recalc(eval::default_registry());
  auto xlsx_or = write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(xlsx_or)) << xlsx_or.error().message();
  ZipReader xlsx;
  ASSERT_TRUE(static_cast<bool>(xlsx.open(SpanOf(xlsx_or.value()))));
  auto sheet_xml_or = xlsx.read_entry("xl/worksheets/sheet1.xml");
  ASSERT_TRUE(static_cast<bool>(sheet_xml_or));
  const std::string sheet_xml(sheet_xml_or.value().begin(), sheet_xml_or.value().end());
  auto xlsb_or = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(xlsb_or)) << xlsb_or.error().message();
  ZipReader xlsb;
  ASSERT_TRUE(static_cast<bool>(xlsb.open(SpanOf(xlsb_or.value()))));
  auto sheet_bin_or = xlsb.read_entry("xl/worksheets/sheet1.bin");
  ASSERT_TRUE(static_cast<bool>(sheet_bin_or));
  row = 9;
  for (const Case& c : cases) {
    SCOPED_TRACE(c.formula);
    const std::string ref = "E" + std::to_string(row + 1U);
    const std::size_t at = sheet_xml.find("<c r=\"" + ref + "\"");
    ASSERT_NE(at, std::string::npos);
    const std::string start = sheet_xml.substr(at, sheet_xml.find('>', at) - at);
    EXPECT_EQ(start.find(" cm=\"") != std::string::npos, c.cm) << start;
    if (c.tab != 0U) {
      EXPECT_EQ(CallClass(AnchoredRgce(sheet_bin_or.value(), row, 4U), c.tab), 0x22U);
    }
    row += 4U;
  }
}

// The same holds at the reference-class parameter of every built-in that has one: the parameter class, not the
// function, decides. Each row is as Excel 365 saved it.
TEST(XlsbWriter, ComputedNamesAtEveryReferenceClassParameterTakeCm) {
  struct Case {
    const char* formula;
    bool cm;
  };
  const Case cases[] = {
      {"=ROW(nmSeq)", true},
      {"=ROW(nmLam)", true},
      {"=ROW(nmRef)", true},
      {"=COUNTBLANK(nmSeq)", true},
      {"=COUNTBLANK(nmLam)", true},
      {"=COUNTIF(nmSeq,1)", true},
      {"=COUNTIF(nmLam,1)", true},
      {"=COUNTIF(nmRef,1)", false},
      {"=SUMIF(nmSeq,1)", true},
      {"=SUMIF(nmLam,1)", true},
      {"=AVERAGEIF(nmSeq,1)", true},
      {"=AVERAGEIF(nmLam,1)", true},
      {"=COUNTIFS(nmSeq,1)", true},
      {"=COUNTIFS(nmLam,1)", true},
      {"=SUMIFS(A1:A2,nmSeq,1)", true},
      {"=SUMIFS(A1:A2,nmLam,1)", true},
      {"=MAXIFS(A1:A2,nmSeq,1)", true},
      {"=MAXIFS(A1:A2,nmLam,1)", true},
      {"=ISFORMULA(nmSeq)", true},
      {"=ISFORMULA(nmLam)", true},
      {"=FORMULATEXT(nmSeq)", true},
      {"=FORMULATEXT(nmLam)", true},
      {"=PHONETIC(nmSeq)", true},
      {"=PHONETIC(nmLam)", true},
      {"=SUBTOTAL(9,nmSeq)", true},
      {"=SUBTOTAL(9,nmLam)", true},
      {"=RANK(1,nmSeq)", true},
      {"=RANK(1,nmLam)", true},
      {"=MATCH(1,A1:A2,nmSeq)", true},
      {"=MATCH(1,A1:A2,nmLam)", true},
      {"=ISEVEN(nmSeq)", true},
      {"=ISEVEN(nmLam)", true},
      {"=ISEVEN(nmRef)", false},
      {"=ISODD(nmSeq)", true},
      {"=ISODD(nmLam)", true},
      {"=EDATE(nmSeq,1)", true},
      {"=EDATE(nmLam,1)", true},
      {"=EOMONTH(nmSeq,1)", true},
      {"=EOMONTH(nmLam,1)", true},
      {"=DSUM(nmSeq,1,A1:A2)", true},
      {"=DSUM(nmLam,1,A1:A2)", true},
      {"=FVSCHEDULE(nmSeq,1)", true},
      {"=FVSCHEDULE(nmLam,1)", true},
      {"=NETWORKDAYS(nmSeq,1)", true},
      {"=NETWORKDAYS(nmLam,1)", true},
      {"=BESSELJ(nmSeq,1)", true},
      {"=BESSELJ(nmLam,1)", true},
      {"=IMABS(nmSeq)", true},
      {"=IMABS(nmLam)", true},
      {"=DEC2BIN(nmSeq)", true},
      {"=DEC2BIN(nmLam)", true},
  };
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("Sheet1");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 0, 0, Value::number(1.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 1, 0, Value::number(2.0))));
  for (const auto& [name, body] :
       {std::pair{"nmLam", "LAMBDA(x,x)"}, std::pair{"nmSeq", "SEQUENCE(2)"}, std::pair{"nmRef", "Sheet1!$A$1:$A$2"}}) {
    ASSERT_TRUE(static_cast<bool>(wb.set_defined_name_scoped(name, body, -1))) << name;
  }
  std::uint32_t row = 9;
  for (const Case& c : cases) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, row, 4U, c.formula))) << c.formula;
    row += 4U;
  }
  (void)wb.recalc(eval::default_registry());
  auto xlsx_or = write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(xlsx_or)) << xlsx_or.error().message();
  ZipReader xlsx;
  ASSERT_TRUE(static_cast<bool>(xlsx.open(SpanOf(xlsx_or.value()))));
  auto sheet_xml_or = xlsx.read_entry("xl/worksheets/sheet1.xml");
  ASSERT_TRUE(static_cast<bool>(sheet_xml_or));
  const std::string sheet_xml(sheet_xml_or.value().begin(), sheet_xml_or.value().end());
  row = 9;
  for (const Case& c : cases) {
    SCOPED_TRACE(c.formula);
    const std::size_t at = sheet_xml.find("<c r=\"E" + std::to_string(row + 1U) + "\"");
    ASSERT_NE(at, std::string::npos);
    const std::string start = sheet_xml.substr(at, sheet_xml.find('>', at) - at);
    EXPECT_EQ(start.find(" cm=\"") != std::string::npos, c.cm) << start;
    row += 4U;
  }
}

// A name whose formula calls a reference-returning built-in is taken element by element at a reference-class
// parameter and not at an X or S one, whichever the built-in. Each row is as Excel 365 saved it.
TEST(XlsbWriter, ReferenceCallNamesTakeCmOnlyAtReferenceClassParameters) {
  const char* const bodies[] = {"CHOOSE(1,Sheet1!$A$1:$A$2)", "XLOOKUP(1,Sheet1!$A$1:$A$2,Sheet1!$A$1:$A$2)",
                                "INDIRECT(\"Sheet1!A1:A2\")", "SWITCH(1,1,Sheet1!$A$1:$A$2)",
                                "IFS(TRUE,Sheet1!$A$1:$A$2)", "TAKE(Sheet1!$A$1:$A$2,1)",
                                "DROP(Sheet1!$A$1:$A$2,1)",   "TRIMRANGE(Sheet1!$A$1:$A$2)"};
  const std::pair<const char*, bool> positions[] = {
      {"T(nm)", true}, {"COUNTIF(nm,1)", true}, {"ISEVEN(nm)", true}, {"ROWS(nm)", false}, {"SUM(nm)", false}};
  for (const char* body : bodies) {
    SCOPED_TRACE(body);
    Workbook wb = Workbook::create_empty();
    wb.add_sheet("Sheet1");
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 0, 0, Value::number(1.0))));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0, 1, 0, Value::number(2.0))));
    ASSERT_TRUE(static_cast<bool>(wb.set_defined_name_scoped("nm", body, -1)));
    std::uint32_t row = 9;
    for (const auto& [formula, cm] : positions) {
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, row, 4U, std::string("=") + formula))) << formula;
      row += 4U;
    }
    (void)wb.recalc(eval::default_registry());
    auto xlsx_or = write_ooxml(wb);
    ASSERT_TRUE(static_cast<bool>(xlsx_or)) << xlsx_or.error().message();
    ZipReader xlsx;
    ASSERT_TRUE(static_cast<bool>(xlsx.open(SpanOf(xlsx_or.value()))));
    auto sheet_xml_or = xlsx.read_entry("xl/worksheets/sheet1.xml");
    ASSERT_TRUE(static_cast<bool>(sheet_xml_or));
    const std::string sheet_xml(sheet_xml_or.value().begin(), sheet_xml_or.value().end());
    row = 9;
    for (const auto& [formula, cm] : positions) {
      SCOPED_TRACE(formula);
      const std::size_t at = sheet_xml.find("<c r=\"E" + std::to_string(row + 1U) + "\"");
      ASSERT_NE(at, std::string::npos);
      const std::string start = sheet_xml.substr(at, sheet_xml.find('>', at) - at);
      EXPECT_EQ(start.find(" cm=\"") != std::string::npos, cm) << start;
      row += 4U;
    }
  }
}

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
