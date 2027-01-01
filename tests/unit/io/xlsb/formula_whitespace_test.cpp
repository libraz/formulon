//
// Formula whitespace through `PtgAttrSpace`, against a Mac Excel 365-produced
// `.xlsb` (`tests/fixtures/excel/xlsb_formula_whitespace.xlsb`).
//
// Sheet S holds A1 = 1, A2 = 2 and, from row 3, one formula per row typed
// with whitespace between its tokens: column B as plain text, column C with
// its leading whitespace kept. Excel drops a space before `,`, around `:`,
// inside an array constant and at the end when it reads the text, and stores
// the rest in the token stream, which reads back to the same text.
//
// `tests/fixtures/excel/xlsb_formula_whitespace_placements.xlsb` holds, in
// C1:C6 of its one sheet, formulas typed with whitespace in further
// positions; Excel keeps all of it except the spaces before a line feed.

#include <cstddef>
#include <cstdint>
#include <cstdio>
#include <map>
#include <string>
#include <utility>
#include <vector>

#include "cell.h"
#include "gtest/gtest.h"
#include "io/dynamic_array_formula.h"
#include "io/xlsb/ptg_reader.h"
#include "io/xlsb/ptg_writer.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/record.h"
#include "io/xlsb/writer.h"
#include "io/zip_reader.h"
#include "parser/ast_format.h"
#include "parser/parser.h"
#include "sheet.h"
#include "utils/arena.h"
#include "workbook.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon {
namespace io {
namespace xlsb {
namespace {

std::vector<std::uint8_t> ReadFixture(const char* file = "xlsb_formula_whitespace.xlsb") {
  std::vector<std::uint8_t> out;
  const std::string path = std::string(FORMULON_FIXTURES_DIR) + "/excel/" + file;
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
    out.clear();
  }
  std::fclose(f);
  return out;
}

std::uint32_t U32(ByteSpan span, std::size_t at) {
  return static_cast<std::uint32_t>(span.data[at]) | (static_cast<std::uint32_t>(span.data[at + 1]) << 8) |
         (static_cast<std::uint32_t>(span.data[at + 2]) << 16) | (static_cast<std::uint32_t>(span.data[at + 3]) << 24);
}

/// `rgce` per (row, col) of the fixture's sheet, and its sheet-range table.
struct ExcelTokens {
  std::map<std::pair<std::uint32_t, std::uint32_t>, std::vector<std::uint8_t>> cells;
  SheetRangeTable sheet_ranges;
};

std::vector<XlsbRecord> Records(const std::vector<std::uint8_t>& part) {
  std::vector<XlsbRecord> out;
  ByteSpan cursor{part.data(), part.size()};
  while (cursor.size > 0U) {
    auto record = read_record(cursor);
    if (!record) {
      ADD_FAILURE() << "unreadable record";
      break;
    }
    out.push_back(record.value());
  }
  return out;
}

ExcelTokens ReadExcelTokens(const std::vector<std::uint8_t>& package) {
  ExcelTokens out;
  ZipReader zip;
  EXPECT_TRUE(static_cast<bool>(zip.open(ByteSpan{package.data(), package.size()})));
  auto sheet = zip.read_entry("xl/worksheets/sheet1.bin");
  auto book = zip.read_entry("xl/workbook.bin");
  if (!sheet || !book) {
    ADD_FAILURE() << "fixture parts missing";
    return out;
  }
  std::uint32_t row = 0;
  for (const XlsbRecord& r : Records(sheet.value())) {
    const ByteSpan p = r.payload;
    if (r.type == static_cast<std::uint16_t>(XlsbRecordType::BrtRowHdr)) {
      row = U32(p, 0);
    } else if (r.type >= static_cast<std::uint16_t>(XlsbRecordType::BrtFmlaString) &&
               r.type <= static_cast<std::uint16_t>(XlsbRecordType::BrtFmlaError)) {
      // Cell header, then the cached value, the flags and the formula.
      std::size_t at = 8;
      if (r.type == static_cast<std::uint16_t>(XlsbRecordType::BrtFmlaString)) {
        at += 4U + 2U * U32(p, at);
      } else if (r.type == static_cast<std::uint16_t>(XlsbRecordType::BrtFmlaNum)) {
        at += 8U;
      } else {
        at += 1U;
      }
      at += 2U;
      const std::uint32_t cce = U32(p, at);
      out.cells[{row, U32(p, 0)}] = std::vector<std::uint8_t>(p.data + at + 4, p.data + at + 4 + cce);
    }
  }
  for (const XlsbRecord& r : Records(book.value())) {
    const ByteSpan p = r.payload;
    if (r.type == static_cast<std::uint16_t>(XlsbRecordType::BrtExternSheet)) {
      const std::uint32_t count = U32(p, 0);
      for (std::uint32_t i = 0; i < count; ++i) {
        const std::size_t at = 4U + 12U * i;  // iSupBook, itabFirst, itabLast
        out.sheet_ranges.xti.push_back(
            XtiEntry{0U, static_cast<std::int32_t>(U32(p, at + 4)), static_cast<std::int32_t>(U32(p, at + 8))});
      }
    }
  }
  return out;
}

Workbook Load(const std::vector<std::uint8_t>& package) {
  auto result = read_xlsb(ByteSpan{package.data(), package.size()});
  EXPECT_TRUE(static_cast<bool>(result)) << (result ? "" : result.error().message());
  return result ? std::move(result.value().workbook) : Workbook::create_empty();
}

/// `rgce` with the unused bytes of a leading `PtgMemArea` cleared.
std::vector<std::uint8_t> ClearUnused(std::vector<std::uint8_t> rgce) {
  if (rgce.size() >= 5U && (rgce[0] & 0x1F) == 0x06) {
    std::fill(rgce.begin() + 1, rgce.begin() + 5, 0);
  }
  return rgce;
}

std::string Body(const std::string& formula) {
  return formula.empty() || formula.front() != '=' ? formula : formula.substr(1);
}

struct Row {
  std::uint32_t row;
  const char* plain;      // column B
  const char* preserved;  // column C
};

// What Excel shows for each formula after reopening its own `.xlsb`.
constexpr Row kExcelText[] = {
    {2U, "=- 5", "=- 5"},
    {3U, "=-  5", "=-  5"},
    {4U, "=1 +2", "=1 +2"},
    {5U, "=1+ 2", "=1+ 2"},
    {6U, "=1 + 2", "=1 + 2"},
    {7U, "=1  +   2", "=1  +   2"},
    {8U, "=SUM( 1, 2 )", "=SUM( 1, 2 )"},
    {9U, "=SUM(1, 2)", "=SUM(1, 2)"},
    {10U, "=SUM(1,\n2)", "=SUM(1,\n2)"},
    {11U, "=1+\n2", "=1+\n2"},
    {12U, "=1", "= 1"},
    {13U, "=1+2", "=  1+2"},
    {14U, "=1+2", "=1+2"},
    {15U, "=1+2", "=1+2"},
    {16U, "=1+2", "= 1+2"},
    {17U, "=(1 )+2", "=(1 )+2"},
    {18U, "=( 1+2 )", "=( 1+2 )"},
    {19U, "=SUM(A1:A2)", "=SUM(A1:A2)"},
    {20U, "=SUM(A1:A2)", "=SUM(A1:A2)"},
    {21U, "=SUM(A1:A2)", "=SUM(A1:A2)"},
    {22U, "=1+ 5", "=1+ 5"},
    {23U, "=1 + -5", "=1 + -5"},
    {24U, "=A1 A1", "=A1 A1"},
    {25U, "=A1  A1", "=A1  A1"},
    {26U, "=1 &\"a\"", "=1 &\"a\""},
    {27U, "={1,2}", "={1,2}"},
    {28U, "={1,2}", "={1,2}"},
    {29U, "=-( 5)", "=-( 5)"},
    {30U, "=5 %", "=5 %"},
    {31U, "=SUM(\n1)", "=SUM(\n1)"},
    {32U, "=1+2", "=\n1+2"},
    {33U, "=1+2", "=1+2"},
    {34U, "=IF( A1 >0, 1, 2 )", "=IF( A1 >0, 1, 2 )"},
    {35U, "=A1 =1", "=A1 =1"},
    {36U, "=1 <> 2", "=1 <> 2"},
    {37U, "=1 ^ 2", "=1 ^ 2"},
    {38U, "=\"a\" & \"b\"", "=\"a\" & \"b\""},
    {39U, "=-\n5", "=-\n5"},
};

std::string FormulaAt(const Workbook& wb, std::uint32_t row, std::uint32_t col) {
  const Cell* cell = wb.sheet(0).cell_at(row, col);
  return cell == nullptr ? std::string("<no cell>") : cell->formula_text;
}

// An array constant in a formula without the dynamic-array mark reads back
// behind an implicit `@`, which the text column above, Excel's legacy
// spelling, does not show; those rows carry no whitespace and are skipped.
bool IsArrayConstantRow(const Row& r) {
  return std::string(r.plain).find('{') != std::string::npos;
}

TEST(XlsbFormulaWhitespace, ReadsExcelText) {
  const Workbook wb = Load(ReadFixture());
  ASSERT_GE(wb.sheet_count(), 1U);
  for (const Row& r : kExcelText) {
    if (IsArrayConstantRow(r)) {
      continue;
    }
    EXPECT_EQ(FormulaAt(wb, r.row, 1U), r.plain) << "row " << r.row + 1U;
    EXPECT_EQ(FormulaAt(wb, r.row, 2U), r.preserved) << "row " << r.row + 1U;
  }
}

// Re-encoding the text read back writes Excel's own tokens. Array constants
// are left out: their `PtgArray` carries bytes Excel leaves uninitialised.
TEST(XlsbFormulaWhitespace, EncodesExcelTokens) {
  const std::vector<std::uint8_t> package = ReadFixture();
  const Workbook wb = Load(package);
  const ExcelTokens excel = ReadExcelTokens(package);
  const std::vector<std::string> sheets = {wb.sheet(0).name()};
  const NameTable names;
  std::size_t checked = 0;
  for (const Row& r : kExcelText) {
    for (std::uint32_t col = 1U; col <= 2U; ++col) {
      const Cell* cell = wb.sheet(0).cell_at(r.row, col);
      ASSERT_NE(cell, nullptr) << "row " << r.row + 1U;
      const std::string body = Body(cell->formula_text);
      if (body.find('{') != std::string::npos) {
        continue;
      }
      Arena arena;
      parser::Parser p(body, arena);
      const parser::AstNode* root = p.parse();
      ASSERT_NE(root, nullptr) << body;
      auto encoded = encode_ptgs(
          *root, sheets, excel.sheet_ranges, names, PtgRootClass::kValue, wb.excel_profile().host, std::nullopt,
          cell->dynamic_array ? PtgEvaluation::kDynamicArray : PtgEvaluation::kLegacy, name_shapes(wb, 0), body);
      ASSERT_TRUE(static_cast<bool>(encoded)) << body;
      const auto it = excel.cells.find({r.row, col});
      ASSERT_NE(it, excel.cells.end()) << body;
      EXPECT_EQ(ClearUnused(encoded.value().rgce), ClearUnused(it->second)) << body;
      ++checked;
    }
  }
  EXPECT_EQ(checked, 72U);
}

TEST(XlsbFormulaWhitespace, WriteReadKeepsText) {
  const Workbook wb = Load(ReadFixture());
  auto bytes = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes)) << bytes.error().message();
  const Workbook back = Load(bytes.value());
  for (const Row& r : kExcelText) {
    if (IsArrayConstantRow(r)) {
      continue;
    }
    EXPECT_EQ(FormulaAt(back, r.row, 1U), r.plain) << "row " << r.row + 1U;
    EXPECT_EQ(FormulaAt(back, r.row, 2U), r.preserved) << "row " << r.row + 1U;
  }
}

std::vector<std::uint8_t> Encode(const std::string& body) {
  Arena arena;
  parser::Parser p(body, arena);
  const parser::AstNode* root = p.parse();
  EXPECT_NE(root, nullptr) << body;
  if (root == nullptr) {
    return {};
  }
  auto encoded =
      encode_ptgs(*root, {}, SheetRangeTable{}, NameTable{}, PtgRootClass::kValue, default_excel_profile().host,
                  std::nullopt, PtgEvaluation::kDynamicArray, NameShapes(), body);
  EXPECT_TRUE(static_cast<bool>(encoded)) << body;
  return encoded ? encoded.value().rgce : std::vector<std::uint8_t>{};
}

bool HasAttrSpace(const std::vector<std::uint8_t>& rgce) {
  for (std::size_t i = 0; i + 1U < rgce.size(); ++i) {
    if (rgce[i] == 0x19 && rgce[i + 1U] == 0x40) {
      return true;
    }
  }
  return false;
}

// Whitespace Excel drops on reading, or in a position Excel's tokens do not
// carry it, is not stored, and every such formula encodes as its spaceless
// spelling does.
TEST(XlsbFormulaWhitespace, DropsWhitespaceExcelDoesNotStore) {
  const std::pair<const char*, const char*> cases[] = {
      {"SUM(1 ,2)", "SUM(1,2)"},   {"1+2 ", "1+2"},   {"1+2\n", "1+2"},
      {"1+\n(2)", "1+(2)"},        {"1+\t2", "1+2"},  {"1+ \n2", "1+2"},
      {"SUM(1,2 ,)", "SUM(1,2,)"}, {"1 \n+2", "1+2"}, {"A1: (B1)", "A1:(B1)"},
  };
  for (const auto& [spaced, bare] : cases) {
    const std::vector<std::uint8_t> rgce = Encode(spaced);
    EXPECT_FALSE(HasAttrSpace(rgce)) << spaced;
    EXPECT_EQ(rgce, Encode(bare)) << spaced;
  }
}

// A space between `-` and a number keeps the minus as an operator token, as
// Excel stores it; without one the sign folds into the number.
TEST(XlsbFormulaWhitespace, SpacedMinusStaysAnOperator) {
  EXPECT_EQ(Encode("- 5"), (std::vector<std::uint8_t>{0x19, 0x40, 0x00, 0x01, 0x1E, 0x05, 0x00, 0x13}));
  EXPECT_EQ(Encode(" -5"), (std::vector<std::uint8_t>{0x19, 0x40, 0x00, 0x01, 0x1F, 0, 0, 0, 0, 0, 0, 0x14, 0xC0}));
}

std::string Decode(const std::vector<std::uint8_t>& rgce);

// Mac Excel 16.118 stores `=1+ -A1` as Int(1) Ref(A1) AttrSpace(spaces, 1) Uminus Add: the run before a sign that
// does not fold follows the operand, ahead of the sign token. Encoding writes it there and decoding reads it back.
TEST(XlsbFormulaWhitespace, SpaceBeforeAnUnfoldedSignPrecedesTheSignToken) {
  const std::vector<std::uint8_t> minus = Encode("1+ -A1");
  ASSERT_EQ(minus.size(), 16U);
  EXPECT_EQ(std::vector<std::uint8_t>(minus.begin() + 10, minus.end()),
            (std::vector<std::uint8_t>{0x19, 0x40, 0x00, 0x01, 0x13, 0x03}));
  EXPECT_EQ(Decode(minus), "1+ -A1");
  const std::vector<std::uint8_t> plus = Encode("1+ +A1");
  ASSERT_EQ(plus.size(), 16U);
  EXPECT_EQ(std::vector<std::uint8_t>(plus.begin() + 10, plus.end()),
            (std::vector<std::uint8_t>{0x19, 0x40, 0x00, 0x01, 0x12, 0x03}));
  EXPECT_EQ(Decode(plus), "1+ +A1");
  EXPECT_EQ(Decode({0x1E, 0x05, 0x00, 0x19, 0x40, 0x00, 0x01, 0x13}), " -5");
  EXPECT_EQ(Decode({0x1E, 0x05, 0x00, 0x19, 0x40, 0x01, 0x01, 0x13}), "\n-5");
}

std::string Decode(const std::vector<std::uint8_t>& rgce) {
  Arena arena;
  parser::FormulaWhitespace whitespace;
  auto ast =
      decode_ptgs(ByteSpan{rgce.data(), rgce.size()}, ByteSpan{}, arena, {}, {}, {}, {}, -1, std::nullopt, &whitespace);
  EXPECT_TRUE(static_cast<bool>(ast));
  return ast ? parser::format_formula(*ast.value(), &whitespace) : std::string();
}

// A whitespace type or placement outside the ones Excel writes for formula
// text is skipped rather than guessed at.
TEST(XlsbFormulaWhitespace, SkipsUnknownPlacements) {
  // Spaces before an open parenthesis (type 2) ahead of an operand token, and
  // spaces then line feeds before one token.
  EXPECT_EQ(Decode({0x19, 0x40, 0x02, 0x01, 0x1E, 0x01, 0x00, 0x15}), "(1)");
  EXPECT_EQ(Decode({0x19, 0x40, 0x00, 0x01, 0x19, 0x40, 0x01, 0x01, 0x1E, 0x01, 0x00}), "1");
  // A control attr between the space and its token is transparent.
  EXPECT_EQ(Decode({0x1E, 0x01, 0x00, 0x19, 0x40, 0x04, 0x02, 0x19, 0x08, 0x03, 0x00, 0x42, 0x01, 0x04, 0x00}),
            "SUM(1  )");
}

// What Excel shows for C1:C6 of the placements fixture.
constexpr std::pair<std::uint32_t, const char*> kPlacementText[] = {
    {0U, "=1+ (2)"}, {1U, "=SUM(1\n)"}, {2U, "=NOW( )"}, {3U, "=1+\n2"}, {4U, "=LET(x, 1,\n x)"}, {5U, "=(A1, A2)"},
};

TEST(XlsbFormulaWhitespace, ReadsPlacements) {
  const Workbook wb = Load(ReadFixture("xlsb_formula_whitespace_placements.xlsb"));
  ASSERT_GE(wb.sheet_count(), 1U);
  for (const auto& [row, text] : kPlacementText) {
    EXPECT_EQ(FormulaAt(wb, row, 2U), text) << "row " << row + 1U;
  }
}

TEST(XlsbFormulaWhitespace, EncodesPlacementTokens) {
  const std::vector<std::uint8_t> package = ReadFixture("xlsb_formula_whitespace_placements.xlsb");
  const Workbook wb = Load(package);
  const ExcelTokens excel = ReadExcelTokens(package);
  const std::vector<std::string> sheets = {wb.sheet(0).name()};
  // The fixture's own name indices.
  const NameTable names = {{"_xlfn.LET", 3U}, {"_xlpm.x", 4U}};
  for (const auto& [row, text] : kPlacementText) {
    const Cell* cell = wb.sheet(0).cell_at(row, 2U);
    ASSERT_NE(cell, nullptr) << text;
    const std::string body = Body(cell->formula_text);
    Arena arena;
    parser::Parser p(body, arena);
    const parser::AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << body;
    auto encoded = encode_ptgs(
        *root, sheets, excel.sheet_ranges, names, PtgRootClass::kValue, wb.excel_profile().host, std::nullopt,
        cell->dynamic_array ? PtgEvaluation::kDynamicArray : PtgEvaluation::kLegacy, name_shapes(wb, 0), body);
    ASSERT_TRUE(static_cast<bool>(encoded)) << body << ": " << encoded.error().message();
    const auto it = excel.cells.find({row, 2U});
    ASSERT_NE(it, excel.cells.end()) << body;
    EXPECT_EQ(ClearUnused(encoded.value().rgce), ClearUnused(it->second)) << body;
  }
}

TEST(XlsbFormulaWhitespace, WriteReadKeepsPlacements) {
  const Workbook wb = Load(ReadFixture("xlsb_formula_whitespace_placements.xlsb"));
  auto bytes = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes)) << bytes.error().message();
  const Workbook back = Load(bytes.value());
  for (const auto& [row, text] : kPlacementText) {
    EXPECT_EQ(FormulaAt(back, row, 2U), text) << "row " << row + 1U;
  }
}

std::string HexOf(const std::vector<std::uint8_t>& bytes) {
  static constexpr char kDigits[] = "0123456789abcdef";
  std::string out;
  for (const std::uint8_t b : bytes) {
    out.push_back(kDigits[b >> 4U]);
    out.push_back(kDigits[b & 0x0FU]);
  }
  return out;
}

struct FunctionSpace {
  const char* text;
  const char* rgce;
  bool array = false;  // stored as an array formula
};

// Mac Excel 16.118 stores the run before a function name after the arguments and after a run before the `)`, ahead of
// the call token or of the last jump to it; before a name that is no built-in it stands ahead of the name token.
constexpr FunctionSpace kFunctionSpaces[] = {
    {" SUM( 1, 2 )", "194000011e0100194000011e0200194004011940000142020400"},
    {"1+ SUM(1,2 )", "1e01001e01001e020019400401194000014202040003"},
    {"1+ SUM(A1)", "1e0100240000000000c0194000011910000003"},
    {"1+ SUM(A1 )", "1e0100240000000000c019400401194000011910000003"},
    {"1+ IF(A1,1,2)", "1e0100440000000000c0190207001e010019080e001e020019400001190803004203010003"},
    {"1+ IF(A1,1,2 )", "1e0100440000000000c0190207001e0100190812001e02001940040119400001190803004203010003"},
    {"1+ CHOOSE(1,2,3)", "1e01001e01001904020006000d0018001e020019080e001e030019400001190803004203640003"},
    {"1+ IFERROR(A1,0)", "1e0100440000000000c0198007001e0000194000011908020041e00103"},
    {" IFERROR(A1,0)", "440000000000c0198007001e0000194000011908020041e001"},
    {"1+ PI()", "1e01001940000141130003"},
    {"1+ PI( )", "1e0100194004011940000141130003"},
    {" NOW()", "19410001414a00"},
    {"1+ NOW()", "190100001e010019400001414a0003"},
    {"1+\nSUM(1,2)", "1e01001e01001e0200194001014202040003"},
    {"1+\n SUM(1,2)", "1e01001e01001e020019400101194000014202040003"},
    {"1+ (SUM(1,2))", "1e01001e01001e020042020400194002011503"},
    {"1+( SUM(1,2))", "1e01001e01001e020019400001420204001503"},
    {"SUM( MAX(1,2), MIN(3,4))", "1e01001e020019400001420207001e03001e0400194000014202060042020400"},
    {"- SUM(1,2)", "1e01001e0200194000014202040013"},
    {" -SUM(1,2)", "1e01001e0200420204001940000113"},
    {"1+ LET(x,1,x)", "1e0100230200000023040000001e01002304000000194000014204ff0003"},
    {"1+ LAMBDA(x,x)(1)", "1e0100230100000023040000002304000000194000014203ff001e01004202ff0003", true},
    {"1+ NORM.DIST(1.5,0,1,TRUE )", "1e010023030000001f000000000000f83f1e00001e01001d0119400401194000014205ff0003"},
    {"SUM(A1:A3  INDEX(A1:A3,1))",
     "29260025000000000200000000c000c025000000000200000000c000c01e010022021d00194000010f19100000"},
    {"SUM(A1 : INDEX(A1:A3,2))",
     "292400240000000000c025000000000200000000c000c01e02001940000122021d00194000011119100000"},
    {"SUM((A1, INDEX(A1:A3,2)))", "292000240000000000c025000000000200000000c000c01e02001940000122021d00101519100000"},
    {"1+ NOSUCH(1)", "1e01001940000123050000001e01004202ff0003", true},
    {"1+  NOSUCH(1)", "1e01001940000223050000001e01004202ff0003", true},
    {" IF(A1,1,2)", "440000000000c0190207001e010019080e001e0200194000011908030042030100"},
    {" SUM(A1)", "240000000000c01940000119100000"},
    {"1+  SUM(1,2)", "1e01001e01001e0200194000024202040003"},
};

TEST(XlsbFormulaWhitespace, SpaceBeforeAFunctionNameIsStoredAsExcelStoresIt) {
  // The measured book's own name indices.
  const NameTable names = {
      {"_xlfn.LAMBDA", 1U}, {"_xlfn.LET", 2U}, {"_xlfn.NORM.DIST", 3U}, {"_xlpm.x", 4U}, {"NOSUCH", 5U}};
  for (const FunctionSpace& c : kFunctionSpaces) {
    Arena arena;
    parser::Parser p(c.text, arena);
    const parser::AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << c.text;
    auto encoded = encode_ptgs(*root, {}, SheetRangeTable{}, names, PtgRootClass::kValue, default_excel_profile().host,
                               std::nullopt, c.array ? PtgEvaluation::kDynamicArray : PtgEvaluation::kLegacy,
                               NameShapes(), c.text);
    ASSERT_TRUE(static_cast<bool>(encoded)) << c.text << ": " << encoded.error().message();
    EXPECT_EQ(HexOf(encoded.value().rgce), c.rgce) << c.text;
  }
}

// Mac Excel 16.118 stores and shows the space after a `:` and before a call on both sides of the colon.
TEST(XlsbFormulaWhitespace, SpaceBetweenAColonAndACallStandsOnBothSides) {
  EXPECT_EQ(HexOf(Encode("SUM(A1: INDEX(A1:A3,2))")), HexOf(Encode("SUM(A1 : INDEX(A1:A3,2))")));
}

TEST(XlsbFormulaWhitespace, SpaceBeforeAFunctionNameReadsBack) {
  Workbook wb = Workbook::create_empty();
  Sheet& sheet = wb.sheet(wb.add_sheet("Sheet1"));
  std::uint32_t row = 0;
  for (const FunctionSpace& c : kFunctionSpaces) {
    sheet.set_cell_formula(row, 1U, std::string("=") + c.text);
    if (c.array) {
      sheet.set_cell_dynamic_array(row, 1U, true);
    }
    ++row;
  }
  auto bytes = write_xlsb(wb);
  ASSERT_TRUE(static_cast<bool>(bytes)) << bytes.error().message();
  const Workbook back = Load(bytes.value());
  row = 0;
  for (const FunctionSpace& c : kFunctionSpaces) {
    EXPECT_EQ(FormulaAt(back, row++, 1U), std::string("=") + c.text);
  }
}

// The same placements in other contexts encode and decode to the same text.
TEST(XlsbFormulaWhitespace, PlacementsRoundTripInOtherContexts) {
  const char* const texts[] = {
      "- (5)",     "SUM(1, (2))", "1+ ( 2 )",   "1+ ( (2))", "(1\n)+2", "(1\n )+2",
      "SUM(1\n )", "SUM(1,\n 2)", "IF(1,\n 2)", "RAND( )",   "1+\n 2",
  };
  for (const char* text : texts) {
    EXPECT_EQ(Decode(Encode(text)), text);
  }
}

// Spaces after the commas of a reference list, whose memory token caches its
// rectangles in `rgcb`, round-trip with the list.
TEST(XlsbFormulaWhitespace, UnionListSpacesRoundTrip) {
  const char* const texts[] = {
      "(A1, A2, A3)",        "SUM((A1, A2))",  "SUM((A1, A2), A3)", "INDEX((A1:A2, B1:B2), 1, 1, 2)",
      "AREAS((A1, B1, C1))", "((A1, A2), A3)",
  };
  for (const char* text : texts) {
    Arena enc_arena;
    parser::Parser p(text, enc_arena);
    const parser::AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << text;
    auto encoded =
        encode_ptgs(*root, {}, SheetRangeTable{}, NameTable{}, PtgRootClass::kValue, default_excel_profile().host,
                    std::nullopt, PtgEvaluation::kDynamicArray, NameShapes(), text);
    ASSERT_TRUE(static_cast<bool>(encoded)) << text;
    const EncodedFormula& f = encoded.value();
    Arena dec_arena;
    parser::FormulaWhitespace whitespace;
    auto ast = decode_ptgs(ByteSpan{f.rgce.data(), f.rgce.size()}, ByteSpan{f.rgcb.data(), f.rgcb.size()}, dec_arena,
                           {}, {}, {}, {}, -1, std::nullopt, &whitespace);
    ASSERT_TRUE(static_cast<bool>(ast)) << text << ": " << ast.error().message();
    EXPECT_EQ(parser::format_formula(*ast.value(), &whitespace), text);
  }
}

// A volatile formula keeps `PtgAttrSemi` unless a whitespace attr opens it.
TEST(XlsbFormulaWhitespace, VolatileFlagRidesOnAnOpeningSpaceAttr) {
  EXPECT_EQ(Encode("NOW( )"), (std::vector<std::uint8_t>{0x19, 0x41, 0x04, 0x01, 0x41, 0x4A, 0x00}));
  EXPECT_EQ(Encode("NOW()"), (std::vector<std::uint8_t>{0x19, 0x01, 0x00, 0x00, 0x41, 0x4A, 0x00}));
  EXPECT_EQ(Encode("1+NOW( )"), (std::vector<std::uint8_t>{0x19, 0x01, 0x00, 0x00, 0x1E, 0x01, 0x00, 0x19, 0x40, 0x04,
                                                           0x01, 0x41, 0x4A, 0x00, 0x03}));
}

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
