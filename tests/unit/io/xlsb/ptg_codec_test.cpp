// XLSB Ptg codec tests grouped by reference, function, scalar, and validation behavior.

#include <algorithm>
#include <cstdint>
#include <cstdio>
#include <cstring>
#include <initializer_list>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_set>
#include <utility>
#include <vector>

#include "eval/builtin_names.h"
#include "eval/eval_profile_scope.h"
#include "eval/function_registry.h"
#include "eval/tree_walker.h"
#include "eval/tree_walker_lazy_table.h"
#include "gtest/gtest.h"
#include "io/future_functions.h"
#include "io/xlsb/ptg_reader.h"
#include "io/xlsb/ptg_writer.h"
#include "io/xlsb/record_writer.h"
#include "parser/ast.h"
#include "parser/ast_format.h"
#include "parser/func_id_table.h"
#include "parser/parser.h"
#include "ptg_codec_test_helpers.h"
#include "utils/arena.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {
using namespace ptg_codec_test_support;
TEST(XlsbPtgCodec, ArithmeticWithPrecedence) {
  // `A1+B2*3`: PtgRef, PtgRef, PtgInt, PtgMul, PtgAdd.
  EXPECT_EQ(RoundTrip("A1+B2*3"), "A1+B2*3");
}
TEST(XlsbPtgCodec, SxNameHooksEncodeAndDecodePivotNameOperands) {
  Arena parse_arena;
  parser::Parser p("Alpha+Beta", parse_arena);
  const parser::AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  const auto encode_hook = [](const parser::AstNode& node) -> std::optional<std::uint32_t> {
    return node.as_name() == "Beta" ? std::optional<std::uint32_t>(7U) : std::nullopt;
  };
  // Without a hook the names resolve through the (empty) name table and the encode fails.
  EXPECT_FALSE(encode_ptgs(*root, {}, {}, {}, PtgRootClass::kValue, default_excel_profile().host).has_value());
  NameTable names;
  names.emplace("Alpha", 1U);
  auto encoded = encode_ptgs(*root, {}, {}, names, PtgRootClass::kValue, default_excel_profile().host, std::nullopt,
                             PtgEvaluation::kDynamicArray, NameShapes(), {}, encode_hook);
  ASSERT_TRUE(encoded.has_value()) << encoded.error().message();
  const std::vector<std::uint8_t>& rgce = encoded.value().rgce;
  const std::vector<std::uint8_t> tail = {0x18, 0x1D, 0x07, 0x00, 0x00, 0x00, 0x03};
  ASSERT_GE(rgce.size(), tail.size());
  EXPECT_TRUE(std::equal(tail.begin(), tail.end(), rgce.end() - static_cast<std::ptrdiff_t>(tail.size())));

  const std::vector<std::uint8_t> stream = {0x18, 0x1D, 0x02, 0x00, 0x00, 0x00, 0x18,
                                            0x1D, 0x00, 0x00, 0x00, 0x00, 0x03};
  const ByteSpan span{stream.data(), stream.size()};
  Arena arena;
  EXPECT_FALSE(decode_ptgs(span, {}, arena, {}, {}, {}, {}).has_value());
  const auto decode_hook = [](std::uint32_t index, Arena& a) -> Expected<parser::AstNode*, Error> {
    return parser::make_name_ref(a, a.intern(index == 0U ? "First" : "Third"));
  };
  auto decoded = decode_ptgs(span, {}, arena, {}, {}, {}, {}, -1, std::nullopt, nullptr, nullptr, decode_hook);
  ASSERT_TRUE(decoded.has_value()) << decoded.error().message();
  EXPECT_EQ(parser::format_formula(*decoded.value()), "Third+First");
}

TEST(XlsbPtgCodec, NegativeNumberLiteralOperandEncodesWithoutPtgParen) {
  Arena arena;
  parser::AstNode* lhs = parser::make_literal(arena, Value::number(2.0));
  parser::AstNode* rhs = parser::make_literal(arena, Value::number(-1.0));
  parser::AstNode* root = parser::make_binary_op(arena, parser::BinOp::Mul, lhs, rhs);
  ASSERT_NE(root, nullptr);
  auto encoded = encode_ptgs(*root, {}, {}, {}, PtgRootClass::kValue, default_excel_profile().host);
  ASSERT_TRUE(encoded.has_value()) << encoded.error().message();
  const std::vector<std::uint8_t>& rgce = encoded.value().rgce;
  EXPECT_EQ(std::count(rgce.begin(), rgce.end(), static_cast<std::uint8_t>(0x15)), 0);
  EXPECT_EQ(rgce.back(), 0x05);
}

TEST(XlsbPtgCodec, AttrChooseSkipsU16JumpOffsets) {
  // PtgInt(1), followed by PtgAttrChoose with count=1 and two 16-bit
  // jump offsets. [MS-XLSB] 2.5.98.25 defines rgOffset as an array of
  // 2-byte unsigned integers, which every independent decoder of this
  // record agrees on, not 4-byte -- the control-flow table is irrelevant after
  // XLSB has already selected its cached formula path, but its wire
  // width must be consumed exactly or the following Ptg stream is
  // misaligned.
  const std::vector<std::uint8_t> rgce = {
      0x1E, 0x01, 0x00,  // PtgInt 1
      0x19, 0x04,        // PtgAttrChoose
      0x01, 0x00,        // u16 count=1
      0x00, 0x00,        // jump offset 0 (u16)
      0x04, 0x00,        // jump offset 1 (u16)
  };
  Arena arena;
  auto decoded = decode_ptgs(ByteSpan{rgce.data(), rgce.size()}, {}, arena, {}, {}, {}, {});
  ASSERT_TRUE(static_cast<bool>(decoded)) << (decoded ? "" : decoded.error().message());
  EXPECT_EQ(parser::format_formula(*decoded.value()), "1");
}
TEST(XlsbPtgCodec, AttrChooseWithMultipleBranchesSkipsU16JumpOffsets) {
  // Same as above but cOffset=2 (three CHOOSE branches), followed by a
  // PtgFuncVar(id=100, CHOOSE) to prove the stream realigns correctly
  // onto a real function token after a wider jump table.
  const std::vector<std::uint8_t> rgce = {
      0x1E, 0x02, 0x00,        // PtgInt 2 (index)
      0x1E, 0x0A, 0x00,        // PtgInt 10 (branch 1)
      0x1E, 0x14, 0x00,        // PtgInt 20 (branch 2)
      0x1E, 0x1E, 0x00,        // PtgInt 30 (branch 3)
      0x19, 0x04,              // PtgAttrChoose
      0x02, 0x00,              // u16 count=2 -> 3 offsets
      0x00, 0x00,              // jump offset 0 (u16)
      0x02, 0x00,              // jump offset 1 (u16)
      0x04, 0x00,              // jump offset 2 (u16)
      0x22, 0x04, 0x64, 0x00,  // PtgFuncVar, argc=4, iftab=100 (CHOOSE)
  };
  Arena arena;
  auto decoded = decode_ptgs(ByteSpan{rgce.data(), rgce.size()}, {}, arena, {}, {}, {}, {});
  ASSERT_TRUE(static_cast<bool>(decoded)) << (decoded ? "" : decoded.error().message());
  EXPECT_EQ(parser::format_formula(*decoded.value()), "CHOOSE(2,10,20,30)");
}
TEST(XlsbPtgCodec, NameLocalToAnotherSheetDecodesSheetQualified) {
  const std::vector<std::string> sheets = {"Sheet1", "My Sheet"};
  const std::vector<XlsbName> names = {XlsbName{1, "Local", false}, XlsbName{0, "Own", false},
                                       XlsbName{-1, "Global", false}};
  std::vector<XlsbSheetRange> ranges(1);
  ranges[0].itab_first = 1;
  ranges[0].itab_last = 1;
  struct Case {
    std::vector<std::uint8_t> rgce;
    const char* want;
  };
  const Case cases[] = {
      {{0x23, 0x01, 0x00, 0x00, 0x00}, "'My Sheet'!Local"},
      {{0x23, 0x02, 0x00, 0x00, 0x00}, "Own"},
      {{0x23, 0x03, 0x00, 0x00, 0x00}, "Global"},
      {{0x39, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00}, "'My Sheet'!Local"},
      {{0x39, 0x00, 0x00, 0x02, 0x00, 0x00, 0x00}, "Sheet1!Own"},
      {{0x39, 0x00, 0x00, 0x03, 0x00, 0x00, 0x00}, "[0]!Global"},
  };
  for (const Case& c : cases) {
    Arena arena;
    auto decoded = decode_ptgs(ByteSpan{c.rgce.data(), c.rgce.size()}, {}, arena, sheets, names, ranges, {},
                               /*host_itab=*/0);
    ASSERT_TRUE(static_cast<bool>(decoded)) << (decoded ? "" : decoded.error().message());
    EXPECT_EQ(parser::format_formula(*decoded.value()), c.want);
  }
}
// A parenthesised name before PtgFuncVar(255) stays a call of the parenthesised expression, as the text parses.
TEST(XlsbPtgCodec, ParenthesisedNameCalleeKeepsItsParentheses) {
  const std::vector<std::string> sheets = {"Sheet1"};
  const std::vector<XlsbName> names = {XlsbName{-1, "Fn", false}};
  struct Case {
    std::vector<std::uint8_t> rgce;
    const char* want;
  };
  const Case cases[] = {
      {{0x23, 0x01, 0x00, 0x00, 0x00, 0x15, 0x1E, 0x03, 0x00, 0x42, 0x02, 0xFF, 0x00}, "(Fn)(3)"},
      {{0x23, 0x01, 0x00, 0x00, 0x00, 0x1E, 0x03, 0x00, 0x42, 0x02, 0xFF, 0x00}, "Fn(3)"},
  };
  for (const Case& c : cases) {
    Arena arena;
    auto decoded = decode_ptgs(ByteSpan{c.rgce.data(), c.rgce.size()}, {}, arena, sheets, names, {}, {},
                               /*host_itab=*/0);
    ASSERT_TRUE(static_cast<bool>(decoded)) << (decoded ? "" : decoded.error().message());
    EXPECT_EQ(parser::format_formula(*decoded.value()), c.want);
  }
}
TEST(XlsbPtgCodec, WorkbookNameHiddenByAHostLocalNameDecodesSelfBookQualified) {
  const std::vector<std::string> sheets = {"Sheet1", "Sheet2"};
  const std::vector<XlsbName> hidden = {XlsbName{0, "print_area", false}, XlsbName{-1, "Print_Area", false}};
  const std::vector<XlsbName> alone = {XlsbName{-1, "Print_Area", false}};
  struct Case {
    const std::vector<XlsbName>& names;
    std::uint8_t ilbl;
    std::int32_t host;
    const char* want;
  };
  const Case cases[] = {
      {hidden, 2, 0, "[0]!Print_Area"},  // the host sheet's local name hides the workbook one
      {hidden, 1, 0, "print_area"},      // the local name itself stays bare
      {hidden, 2, 1, "Print_Area"},      // another sheet sees the workbook name
      {hidden, 2, -1, "Print_Area"},     // no host sheet
      {alone, 1, 0, "Print_Area"},       // nothing hides it
  };
  for (const Case& c : cases) {
    const std::vector<std::uint8_t> rgce = {0x23, c.ilbl, 0x00, 0x00, 0x00};
    Arena arena;
    auto decoded = decode_ptgs(ByteSpan{rgce.data(), rgce.size()}, {}, arena, sheets, c.names, {}, {}, c.host);
    ASSERT_TRUE(static_cast<bool>(decoded)) << (decoded ? "" : decoded.error().message());
    EXPECT_EQ(parser::format_formula(*decoded.value()), c.want) << "ilbl=" << int{c.ilbl} << " host=" << c.host;
    // The host sheet's local names handed in by a sheet reader resolve the same way.
    const std::vector<std::size_t> host_local = local_name_positions(c.names, c.host);
    auto shared = decode_ptgs(ByteSpan{rgce.data(), rgce.size()}, {}, arena, sheets, c.names, {}, {}, c.host,
                              std::nullopt, nullptr, nullptr, nullptr, &host_local);
    ASSERT_TRUE(static_cast<bool>(shared)) << (shared ? "" : shared.error().message());
    EXPECT_EQ(parser::format_formula(*shared.value()), c.want) << "ilbl=" << int{c.ilbl} << " host=" << c.host;
  }
}
TEST(XlsbPtgCodec, WorkbookNameHiddenByTheHostLocalNameEncodesPtgName) {
  const std::vector<std::string> sheets = {"Sheet1", "Sheet2"};
  NameTable table;
  table.emplace(sheet_scoped_name_key(0, "Print_Area"), 1U);
  table.emplace(sheet_scoped_name_key(-1, "Print_Area"), 2U);
  struct Case {
    std::int32_t host;
    std::vector<std::uint8_t> want;
  };
  const Case cases[] = {
      {0, {0x43, 0x02, 0x00, 0x00, 0x00}},               // hidden on its host: PtgName of the workbook record
      {1, {0x59, 0x00, 0x00, 0x02, 0x00, 0x00, 0x00}},   // not hidden there: the explicit PtgNameX
      {-1, {0x59, 0x00, 0x00, 0x02, 0x00, 0x00, 0x00}},  // no host sheet
  };
  for (const Case& c : cases) {
    Arena arena;
    parser::Parser p("[0]!Print_Area", arena);
    parser::AstNode* root = p.parse();
    ASSERT_NE(root, nullptr);
    SheetRangeTable ranges;
    std::unordered_set<std::uint64_t> seen;
    collect_ptg_sheet_ranges(*root, sheets, ranges, seen);
    auto encoded = encode_ptgs(*root, sheets, ranges, table, PtgRootClass::kValue, default_excel_profile().host,
                               std::nullopt, PtgEvaluation::kDynamicArray, NameShapes(), {}, nullptr, c.host);
    ASSERT_TRUE(static_cast<bool>(encoded)) << (encoded ? "" : encoded.error().message());
    EXPECT_EQ(encoded.value().rgce, c.want) << "host=" << c.host;
  }
}
TEST(XlsbPtgCodec, SheetQualifiedNameEncodesPtgNameX) {
  const std::vector<std::string> sheets = {"Sheet1", "Sheet2"};
  NameTable table;
  table.emplace(sheet_scoped_name_key(1, "Local"), 1U);
  table.emplace(sheet_scoped_name_key(1, "Fn"), 2U);
  const std::vector<XlsbName> names = {XlsbName{1, "Local", false}, XlsbName{1, "Fn", false}};
  struct Case {
    const char* formula;
    std::vector<std::uint8_t> want;
  };
  const Case cases[] = {
      {"Sheet2!Local", {0x59, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00}},
      {"Sheet2!Fn(3)", {0x39, 0x00, 0x00, 0x02, 0x00, 0x00, 0x00, 0x1E, 0x03, 0x00, 0x42, 0x02, 0xFF, 0x00}},
  };
  for (const Case& c : cases) {
    Arena arena;
    parser::Parser p(c.formula, arena);
    parser::AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << c.formula;
    SheetRangeTable ranges;
    std::unordered_set<std::uint64_t> seen;
    collect_ptg_sheet_ranges(*root, sheets, ranges, seen);
    ASSERT_EQ(ranges.xti.size(), 1U) << c.formula;
    EXPECT_EQ(ranges.xti[0].first, -2);
    EXPECT_EQ(ranges.xti[0].last, -2);
    auto encoded = encode_ptgs(*root, sheets, ranges, table, PtgRootClass::kValue, default_excel_profile().host);
    ASSERT_TRUE(static_cast<bool>(encoded)) << c.formula << " | " << (encoded ? "" : encoded.error().message());
    EXPECT_EQ(encoded.value().rgce, c.want) << c.formula;

    const std::vector<XlsbSheetRange> decode_ranges = {XlsbSheetRange{-2, -2}};
    Arena dec_arena;
    auto decoded = decode_ptgs(ByteSpan{encoded.value().rgce.data(), encoded.value().rgce.size()}, {}, dec_arena,
                               sheets, names, decode_ranges, {}, /*host_itab=*/0);
    ASSERT_TRUE(static_cast<bool>(decoded)) << (decoded ? "" : decoded.error().message());
    EXPECT_EQ(parser::format_formula(*decoded.value()), c.formula);
  }
}
TEST(XlsbPtgCodec, CellReferenceCalleeMatchesExcelBytes) {
  const std::vector<std::string> sheets = {"Sheet1"};
  struct Case {
    const char* formula;
    std::vector<std::uint8_t> want;
  };
  const Case cases[] = {
      {"A1(1)", {0x24, 0x00, 0x00, 0x00, 0x00, 0x00, 0xC0, 0x1E, 0x01, 0x00, 0x42, 0x02, 0xFF, 0x00}},
      {"Sheet1!LOG10(100)",
       {0x3A, 0x00, 0x00, 0x09, 0x00, 0x00, 0x00, 0x3C, 0xE1, 0x1E, 0x64, 0x00, 0x42, 0x02, 0xFF, 0x00}},
  };
  for (const Case& c : cases) {
    Arena arena;
    parser::Parser p(c.formula, arena);
    parser::AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << c.formula;
    SheetRangeTable ranges;
    std::unordered_set<std::uint64_t> seen;
    collect_ptg_sheet_ranges(*root, sheets, ranges, seen);
    auto encoded = encode_ptgs(*root, sheets, ranges, {}, PtgRootClass::kValue, default_excel_profile().host);
    ASSERT_TRUE(static_cast<bool>(encoded)) << c.formula << " | " << (encoded ? "" : encoded.error().message());
    EXPECT_EQ(encoded.value().rgce, c.want) << c.formula;

    std::vector<XlsbSheetRange> decode_ranges;
    for (const XtiEntry& entry : ranges.xti) {
      decode_ranges.push_back(XlsbSheetRange{entry.first, entry.last});
    }
    Arena dec_arena;
    auto decoded = decode_ptgs(ByteSpan{c.want.data(), c.want.size()}, {}, dec_arena, sheets, {}, decode_ranges, {},
                               /*host_itab=*/0);
    ASSERT_TRUE(static_cast<bool>(decoded)) << (decoded ? "" : decoded.error().message());
    EXPECT_EQ(parser::format_formula(*decoded.value()), c.formula);
  }
}
TEST(XlsbPtgCodec, ReferenceOperationsMatchExcelBytes) {
  const std::vector<std::uint8_t> a1a2 = {0x25, 0x00, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x00, 0xC0, 0x00, 0xC0};
  const std::vector<std::uint8_t> b1b2 = {0x25, 0x00, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0xC0, 0x01, 0xC0};
  const std::vector<std::uint8_t> a1b2 = {0x25, 0x00, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x00, 0xC0, 0x01, 0xC0};
  const std::vector<std::uint8_t> b1c3 = {0x25, 0x00, 0x00, 0x00, 0x00, 0x02, 0x00, 0x00, 0x00, 0x01, 0xC0, 0x02, 0xC0};
  const std::vector<std::uint8_t> a1 = {0x24, 0x00, 0x00, 0x00, 0x00, 0x00, 0xC0};
  const std::vector<std::uint8_t> b1 = {0x24, 0x00, 0x00, 0x00, 0x00, 0x01, 0xC0};
  auto cat = [](std::initializer_list<std::vector<std::uint8_t>> parts) {
    std::vector<std::uint8_t> out;
    for (const auto& part : parts) {
      out.insert(out.end(), part.begin(), part.end());
    }
    return out;
  };
  const std::vector<std::uint8_t> mem_area = {0x00, 0x00, 0x00, 0x00, 0x1B, 0x00};  // unused + cce 27
  const std::vector<std::uint8_t> attr_sum = {0x19, 0x10, 0x00, 0x00};
  // rgcb: rectangle count, then rwFirst, rwLast, colFirst, colLast (u32 each).
  const std::vector<std::uint8_t> rect_b1b2 = {0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x01, 0x00,
                                               0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00};
  struct Case {
    const char* formula;
    std::vector<std::uint8_t> rgce;
    std::vector<std::uint8_t> rgcb;
  };
  const Case cases[] = {
      {"(A1:A2,B1:B2)", cat({{0x47, 0x0F, 0x00, 0x00, 0x00, 0x1B, 0x00}, a1a2, b1b2, {0x10, 0x15}}), {}},
      {"(A1,B1)", cat({{0x47, 0x0F, 0x00, 0x00, 0x00, 0x0F, 0x00}, a1, b1, {0x10, 0x15}}), {}},
      {"A1 B1", cat({{0x47, 0x00, 0x00, 0x00, 0x00, 0x0F, 0x00}, a1, b1, {0x0F}}), {}},
      {"SUM((A1:A2,B1:B2))",
       cat({{0x26}, mem_area, a1a2, b1b2, {0x10, 0x15}, attr_sum}),
       {0x02, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
        0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00}},
      {"A1:B2 B1:C3", cat({{0x46}, mem_area, a1b2, b1c3, {0x0F}}), rect_b1b2},
      {"SUM(A1:B2 B1:C3)", cat({{0x26}, mem_area, a1b2, b1c3, {0x0F}, attr_sum}), rect_b1b2},
  };
  for (const Case& c : cases) {
    const EncodedFormula encoded = EncodeOnSheet1(c.formula, PtgRootClass::kValue);
    EXPECT_EQ(encoded.rgce, c.rgce) << c.formula;
    EXPECT_EQ(encoded.rgcb, c.rgcb) << c.formula;
  }
}
TEST(XlsbPtgCodec, NameBodyReferenceOperationsMatchExcelBytes) {
  const std::vector<std::uint8_t> a1a2 = {0x3B, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x01,
                                          0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00};
  const std::vector<std::uint8_t> b1b2 = {0x3B, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x01,
                                          0x00, 0x00, 0x00, 0x01, 0x00, 0x01, 0x00};
  const std::vector<std::uint8_t> a1b2 = {0x3B, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x01,
                                          0x00, 0x00, 0x00, 0x00, 0x00, 0x01, 0x00};
  const std::vector<std::uint8_t> b1c3 = {0x3B, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x02,
                                          0x00, 0x00, 0x00, 0x01, 0x00, 0x02, 0x00};
  std::vector<std::uint8_t> union_want = {0x29, 0x1F, 0x00};
  for (const auto* part : {&a1a2, &b1b2}) {
    union_want.insert(union_want.end(), part->begin(), part->end());
  }
  union_want.insert(union_want.end(), {0x10, 0x15});
  std::vector<std::uint8_t> isect_want = {0x29, 0x1F, 0x00};
  for (const auto* part : {&a1b2, &b1c3}) {
    isect_want.insert(isect_want.end(), part->begin(), part->end());
  }
  isect_want.push_back(0x0F);
  EXPECT_EQ(EncodeOnSheet1("(Sheet1!$A$1:$A$2,Sheet1!$B$1:$B$2)", PtgRootClass::kReference).rgce, union_want);
  EXPECT_EQ(EncodeOnSheet1("Sheet1!$A$1:$B$2 Sheet1!$B$1:$C$3", PtgRootClass::kReference).rgce, isect_want);

  // A bare union body stores no PtgParen; a parenthesised one keeps it.
  const std::vector<std::uint8_t> a1 = {0x3A, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00};
  const std::vector<std::uint8_t> b1 = {0x3A, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x01, 0x00};
  const std::vector<std::uint8_t> a2 = {0x3A, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x00, 0x00};
  std::vector<std::uint8_t> bare_want = {0x29, 0x1D, 0x00};
  for (const auto* part : {&a1, &b1}) {
    bare_want.insert(bare_want.end(), part->begin(), part->end());
  }
  bare_want.push_back(0x10);
  bare_want.insert(bare_want.end(), a2.begin(), a2.end());
  bare_want.push_back(0x10);
  std::vector<std::uint8_t> paren_want = {0x29, 0x13, 0x00};
  for (const auto* part : {&a1, &b1}) {
    paren_want.insert(paren_want.end(), part->begin(), part->end());
  }
  paren_want.insert(paren_want.end(), {0x10, 0x15});
  EXPECT_EQ(EncodeOnSheet1("Sheet1!$A$1,Sheet1!$B$1,Sheet1!$A$2", PtgRootClass::kReference).rgce, bare_want);
  EXPECT_EQ(EncodeOnSheet1("(Sheet1!$A$1,Sheet1!$B$1)", PtgRootClass::kReference).rgce, paren_want);
}
// A reference list chains binary `PtgUnion`s, `a b UNION c UNION`, and reads
// back as the one list; a parenthesised inner list stays nested.
TEST(XlsbPtgCodec, UnionListsRoundTrip) {
  const char* const formulas[] = {
      "(A1,A2,A3)",        "((A1,A2),A3)",        "(A1,(A2,A3))",    "(A1:A2,B1:B2,C1:C2,D1)",
      "SUM((A1,A2))",      "SUM((A1,A2,A3))",     "SUM((A1,A2),A3)", "INDEX((A1:A2,B1:B2),1,1,2)",
      "AREAS((A1,B1,C1))", "AREAS(((A1,B1),C1))",
  };
  for (const char* formula : formulas) {
    EXPECT_EQ(RoundTrip(formula), formula);
  }
  const std::vector<std::uint8_t> a1 = {0x24, 0x00, 0x00, 0x00, 0x00, 0x00, 0xC0};
  const std::vector<std::uint8_t> b1 = {0x24, 0x00, 0x00, 0x00, 0x00, 0x01, 0xC0};
  const std::vector<std::uint8_t> c1 = {0x24, 0x00, 0x00, 0x00, 0x00, 0x02, 0xC0};
  std::vector<std::uint8_t> want = {0x47, 0x0F, 0x00, 0x00, 0x00, 0x17, 0x00};
  for (const auto* part : {&a1, &b1}) {
    want.insert(want.end(), part->begin(), part->end());
  }
  want.push_back(0x10);
  want.insert(want.end(), c1.begin(), c1.end());
  want.insert(want.end(), {0x10, 0x15});
  EXPECT_EQ(EncodeOnSheet1("(A1,B1,C1)", PtgRootClass::kValue).rgce, want);
}
TEST(XlsbPtgCodec, ParenthesesBecomePtgParen) {
  struct Case {
    const char* formula;
    std::vector<std::uint8_t> rgce;
  };
  const Case cases[] = {
      {"(1+2)*3", {0x1E, 0x01, 0x00, 0x1E, 0x02, 0x00, 0x03, 0x15, 0x1E, 0x03, 0x00, 0x05}},
      {"-(1+2)", {0x1E, 0x01, 0x00, 0x1E, 0x02, 0x00, 0x03, 0x15, 0x13}},
      {"2^(1+1)", {0x1E, 0x02, 0x00, 0x1E, 0x01, 0x00, 0x1E, 0x01, 0x00, 0x03, 0x15, 0x07}},
      {"(A1:A2)(1)", {0x25, 0x00, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x00, 0xC0,
                      0x00, 0xC0, 0x15, 0x1E, 0x01, 0x00, 0x42, 0x02, 0xFF, 0x00}},
      {"A1:A2(1)", {0x25, 0x00, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x00,
                    0xC0, 0x00, 0xC0, 0x1E, 0x01, 0x00, 0x42, 0x02, 0xFF, 0x00}},
  };
  for (const Case& c : cases) {
    EXPECT_EQ(EncodeOnSheet1(c.formula, PtgRootClass::kValue).rgce, c.rgce) << c.formula;
    EXPECT_EQ(RoundTrip(c.formula), c.formula);
  }
}
TEST(XlsbPtgCodec, EveryBuiltinHasAnXlsbEncoding) {
  std::vector<std::string> missing;
  // Every built-in as entry stores it on the host that knows the most (`JIS` stores as `DBCS`).
  const eval::ScopedEvalProfile profile_scope(win_365_ja_jp_profile());
  auto check = [&missing](std::string_view name) {
    const std::string_view stored = eval::entered_builtin_spelling(name);
    if (parser::lookup_func_by_name(stored) == nullptr && !xlsb_uses_hidden_name(stored) &&
        classify_storage_prefix(stored) == parser::StoragePrefixKind::None) {
      missing.emplace_back(name);
    }
  };
  eval::default_registry().for_each_name(
      [](std::string_view name, void* ctx) { (*static_cast<decltype(check)*>(ctx))(name); }, &check);
  for (const char* const* p = eval::lazy_form_names(); *p != nullptr; ++p) {
    check(*p);
  }
  EXPECT_TRUE(missing.empty()) << (missing.empty() ? "" : missing.front());
}
// A built-in either has a class row or is one Excel classified V in every
// slot (`parameter_class_value_only.txt`, written by the class harvest), so
// none reads V only because nobody asked Excel.
TEST(XlsbPtgCodec, EveryBuiltinParameterClassIsMeasured) {
  std::unordered_set<std::string> value_only;
  {
    const std::string path = std::string(FORMULON_FIXTURES_DIR) + "/excel/parameter_class_value_only.txt";
    FILE* f = std::fopen(path.c_str(), "rb");
    ASSERT_NE(f, nullptr) << path;
    char line[128];
    while (std::fgets(line, sizeof(line), f) != nullptr) {
      std::string name(line);
      while (!name.empty() && (name.back() == '\n' || name.back() == '\r')) {
        name.pop_back();
      }
      value_only.insert(name);
    }
    std::fclose(f);
  }
  ASSERT_FALSE(value_only.empty());
  std::vector<std::string> unmeasured;
  auto check = [&](std::string_view name, std::uint32_t max_arity) {
    const std::string stored(name);
    // JIS has no function id (Excel stores the ja-JP spelling as DBCS); Excel refuses an explicit
    // ANCHORARRAY call, reachable only through `#`, whose operand is
    // reference class; and it refuses PY through its formula interfaces.
    if (max_arity == 0U || stored == "JIS" || stored == "ANCHORARRAY" || stored == "PY" ||
        value_only.count(stored) != 0U) {
      return;
    }
    for (std::uint32_t i = 0; i < 8U && i < max_arity; ++i) {
      if (parser::xlsb_parameter_class(stored, i) != 'V') {
        return;
      }
    }
    unmeasured.push_back(stored);
  };
  struct Ctx {
    decltype(check)* fn;
  } ctx{&check};
  eval::default_registry().for_each_name(
      [](std::string_view name, void* raw) {
        const eval::FunctionDef* def = eval::default_registry().lookup(name);
        (*static_cast<Ctx*>(raw)->fn)(name, def != nullptr ? def->max_arity : 1U);
      },
      &ctx);
  for (const char* const* p = eval::lazy_form_names(); *p != nullptr; ++p) {
    std::uint32_t min_arity = 0;
    std::uint32_t max_arity = 1;
    eval::find_lazy_arity(*p, &min_arity, &max_arity);
    check(*p, max_arity);
  }
  std::string listed;
  for (const std::string& name : unmeasured) {
    listed += name + ' ';
  }
  EXPECT_TRUE(unmeasured.empty()) << listed;
}
TEST(XlsbPtgCodec, RelativeReferencesAgainstABaseCellMatchExcelBytes) {
  struct Case {
    const char* formula;
    PtgBaseCell base;
    std::vector<std::uint8_t> rgce;
  };
  const Case cases[] = {
      // sqref "E2:E10 G3:G5": base E2.
      {"E2>F$1", {1U, 4U}, {0x4C, 0x00, 0x00, 0x00, 0x00, 0x00, 0xC0, 0x4C, 0x00, 0x00, 0x00, 0x00, 0x01, 0x40, 0x0D}},
      // sqref "C4:D6": base C4, so A1:B2 sits at negative offsets; a fully
      // absolute area stays `PtgArea`.
      {"SUM(A1:B2)>$A$1:$B$2", {3U, 2U}, {0x2D, 0xFD, 0xFF, 0x0F, 0x00, 0xFE, 0xFF, 0x0F, 0x00, 0xFE, 0xFF,
                                          0xFF, 0xFF, 0x19, 0x10, 0x00, 0x00, 0x45, 0x00, 0x00, 0x00, 0x00,
                                          0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0x01, 0x00, 0x0D}},
  };
  for (const Case& c : cases) {
    Arena arena;
    parser::Parser p(c.formula, arena);
    parser::AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << c.formula;
    auto encoded = encode_ptgs(*root, {}, {}, {}, PtgRootClass::kValue, default_excel_profile().host, c.base);
    ASSERT_TRUE(static_cast<bool>(encoded)) << c.formula << " | " << (encoded ? "" : encoded.error().message());
    EXPECT_EQ(encoded.value().rgce, c.rgce) << c.formula;

    Arena dec_arena;
    auto decoded = decode_ptgs(ByteSpan{c.rgce.data(), c.rgce.size()}, {}, dec_arena, {}, {}, {}, {}, -1, c.base);
    ASSERT_TRUE(static_cast<bool>(decoded)) << c.formula << " | " << (decoded ? "" : decoded.error().message());
    EXPECT_EQ(parser::format_formula(*decoded.value()), c.formula);
  }
}
TEST(XlsbPtgCodec, RelativeOffsetsWrapAroundTheGrid) {
  struct Case {
    const char* formula;
    PtgBaseCell base;
    std::vector<std::uint8_t> rgce;
  };
  const Case cases[] = {
      {"XFD1048576", {0U, 0U}, {0x4C, 0xFF, 0xFF, 0x0F, 0x00, 0xFF, 0xFF}},
      {"A1", {1048575U, 16383U}, {0x4C, 0x01, 0x00, 0x00, 0x00, 0x01, 0xC0}},
      {"$A1", {1048575U, 16383U}, {0x4C, 0x01, 0x00, 0x00, 0x00, 0x00, 0x80}},
      {"A$1", {1048575U, 16383U}, {0x4C, 0x00, 0x00, 0x00, 0x00, 0x01, 0x40}},
      {"A1:B2", {1U, 1U}, {0x4D, 0xFF, 0xFF, 0x0F, 0x00, 0x00, 0x00, 0x00, 0x00, 0xFF, 0xFF, 0x00, 0xC0}},
  };
  for (const Case& c : cases) {
    Arena arena;
    parser::Parser p(c.formula, arena);
    parser::AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << c.formula;
    auto encoded = encode_ptgs(*root, {}, {}, {}, PtgRootClass::kValue, default_excel_profile().host, c.base);
    ASSERT_TRUE(static_cast<bool>(encoded)) << c.formula;
    EXPECT_EQ(encoded.value().rgce, c.rgce) << c.formula;
    Arena dec_arena;
    auto decoded = decode_ptgs(ByteSpan{c.rgce.data(), c.rgce.size()}, {}, dec_arena, {}, {}, {}, {}, -1, c.base);
    ASSERT_TRUE(static_cast<bool>(decoded)) << c.formula;
    EXPECT_EQ(parser::format_formula(*decoded.value()), c.formula);
  }
}
// A relative 3-D reference in a base-cell context is stored as offsets from
// the base, like PtgRefN / PtgAreaN; without a base it keeps absolute fields.
TEST(XlsbPtgCodec, Relative3dReferencesAgainstABaseCellMatchExcelBytes) {
  const std::vector<std::string> sheets = {"Sheet1"};
  struct Case {
    const char* formula;
    std::optional<PtgBaseCell> base;
    std::vector<std::uint8_t> rgce;
  };
  const Case cases[] = {
      // sqref "G1:G3": whole column A is 6 columns left of the base.
      {"SUM(Sheet1!A:A)>0", PtgBaseCell{0U, 6U}, {0x3B, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0xFF,
                                                  0xFF, 0x0F, 0x00, 0xFA, 0x7F, 0xFA, 0x7F, 0x19,
                                                  0x10, 0x00, 0x00, 0x1E, 0x00, 0x00, 0x0D}},
      // sqref "D4": B2 sits two rows and two columns before the base.
      {"Sheet1!B2", PtgBaseCell{3U, 3U}, {0x5A, 0x00, 0x00, 0xFE, 0xFF, 0x0F, 0x00, 0xFE, 0xFF}},
      // No base cell: absolute fields.
      {"Sheet1!B2", std::nullopt, {0x5A, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0xC0}},
  };
  for (const Case& c : cases) {
    Arena arena;
    parser::Parser p(c.formula, arena);
    parser::AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << c.formula;
    SheetRangeTable ranges;
    std::unordered_set<std::uint64_t> seen;
    collect_ptg_sheet_ranges(*root, sheets, ranges, seen);
    auto encoded = encode_ptgs(*root, sheets, ranges, {}, PtgRootClass::kValue, default_excel_profile().host, c.base);
    ASSERT_TRUE(static_cast<bool>(encoded)) << c.formula << " | " << (encoded ? "" : encoded.error().message());
    EXPECT_EQ(encoded.value().rgce, c.rgce) << c.formula;

    std::vector<XlsbSheetRange> decode_ranges;
    for (const XtiEntry& entry : ranges.xti) {
      decode_ranges.push_back(XlsbSheetRange{entry.first, entry.last});
    }
    Arena dec_arena;
    auto decoded =
        decode_ptgs(ByteSpan{c.rgce.data(), c.rgce.size()}, {}, dec_arena, sheets, {}, decode_ranges, {}, -1, c.base);
    ASSERT_TRUE(static_cast<bool>(decoded)) << c.formula << " | " << (decoded ? "" : decoded.error().message());
    EXPECT_EQ(parser::format_formula(*decoded.value()), c.formula);
  }
}
TEST(XlsbPtgCodec, WholeAxisAgainstABaseCellMatchesExcelBytes) {
  // Custom data validations and CF expression rules Excel saved: the relative axis of a whole column or row is an
  // offset from the base cell, a row offset in 20 bits.
  struct Case {
    const char* formula;
    PtgBaseCell base;
    PtgEvaluation evaluation;
    std::vector<std::uint8_t> rgce;
  };
  const Case cases[] = {
      // DV sqref "D1:D10": column A is three columns left of the base.
      {"COUNTIF(A:A,D1)<2", PtgBaseCell{0U, 3U}, PtgEvaluation::kLegacy, {0x2D, 0x00, 0x00, 0x00, 0x00, 0xFF, 0xFF,
                                                                          0x0F, 0x00, 0xFD, 0x7F, 0xFD, 0x7F, 0x4C,
                                                                          0x00, 0x00, 0x00, 0x00, 0x00, 0xC0, 0x41,
                                                                          0x5A, 0x01, 0x1E, 0x02, 0x00, 0x09}},
      // DV sqref "E2:E10": row 1 is one row above the base.
      {"COUNTIF(1:1,E2)<2", PtgBaseCell{1U, 4U}, PtgEvaluation::kLegacy, {0x2D, 0xFF, 0xFF, 0x0F, 0x00, 0xFF, 0xFF,
                                                                          0x0F, 0x00, 0x00, 0x80, 0xFF, 0xBF, 0x4C,
                                                                          0x00, 0x00, 0x00, 0x00, 0x00, 0xC0, 0x41,
                                                                          0x5A, 0x01, 0x1E, 0x02, 0x00, 0x09}},
      // CF sqref "B1:B10": column A is one column left of the base.
      {"COUNTIF(A:A,A1)>1",
       PtgBaseCell{0U, 1U},
       PtgEvaluation::kConditionalFormat,
       {0x2D, 0x00, 0x00, 0x00, 0x00, 0xFF, 0xFF, 0x0F, 0x00, 0xFF, 0x7F, 0xFF, 0x7F, 0x4C,
        0x00, 0x00, 0x00, 0x00, 0xFF, 0xFF, 0x41, 0x5A, 0x01, 0x1E, 0x01, 0x00, 0x0D}},
      // CF sqref "C2:C10": row 1 is one row above the base.
      {"COUNTIF(1:1,C2)>1",
       PtgBaseCell{1U, 2U},
       PtgEvaluation::kConditionalFormat,
       {0x2D, 0xFF, 0xFF, 0x0F, 0x00, 0xFF, 0xFF, 0x0F, 0x00, 0x00, 0x80, 0xFF, 0xBF, 0x4C,
        0x00, 0x00, 0x00, 0x00, 0x00, 0xC0, 0x41, 0x5A, 0x01, 0x1E, 0x01, 0x00, 0x0D}},
  };
  for (const Case& c : cases) {
    Arena arena;
    parser::Parser p(c.formula, arena);
    parser::AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << c.formula;
    auto encoded = encode_ptgs(*root, {}, SheetRangeTable{}, {}, PtgRootClass::kValue, default_excel_profile().host,
                               c.base, c.evaluation);
    ASSERT_TRUE(static_cast<bool>(encoded)) << c.formula << " | " << (encoded ? "" : encoded.error().message());
    EXPECT_EQ(encoded.value().rgce, c.rgce) << c.formula;

    Arena dec_arena;
    auto decoded = decode_ptgs(ByteSpan{c.rgce.data(), c.rgce.size()}, {}, dec_arena, {}, {}, {}, {}, -1, c.base);
    ASSERT_TRUE(static_cast<bool>(decoded)) << c.formula << " | " << (decoded ? "" : decoded.error().message());
    EXPECT_EQ(parser::format_formula(*decoded.value()), c.formula);
  }
}

TEST(XlsbPtgCodec, RelativeTokensNeedABaseCell) {
  EXPECT_EQ(EncodeOnSheet1("A1", PtgRootClass::kValue).rgce,
            (std::vector<std::uint8_t>{0x44, 0x00, 0x00, 0x00, 0x00, 0x00, 0xC0}));
  const std::vector<std::uint8_t> ref_n = {0x4C, 0x00, 0x00, 0x00, 0x00, 0x00, 0xC0};
  Arena arena;
  auto decoded = decode_ptgs(ByteSpan{ref_n.data(), ref_n.size()}, {}, arena, {}, {}, {}, {});
  ASSERT_FALSE(static_cast<bool>(decoded));
  EXPECT_EQ(decoded.error().code, FormulonErrorCode::kIoXlsbUnsupportedPtg);
}

// ROW, COLUMN and TRANSPOSE over a multi-cell reference make the formula an array formula, wherever the call stands,
// except ROW and COLUMN as the direct argument of a forced-array parameter (SUMPRODUCT, CORREL) or an array parameter
// (ROWS, TOCOL, AGGREGATE's array form); TRANSPOSE marks there too. Excel's bytes.
TEST(XlsbPtgCodec, RowColumnTransposeOverAnAreaMarkTheFormula) {
  auto hex = [](const std::vector<std::uint8_t>& bytes) {
    std::string out;
    char digits[3];
    for (const std::uint8_t b : bytes) {
      std::snprintf(digits, sizeof(digits), "%02x", b);
      out += digits;
    }
    return out;
  };
  const struct {
    const char* formula;
    bool dynamic;
    std::string rgce;
  } cases[] = {
      {"SUM(COLUMN(OFFSET(P3,0,0,1,2)))", true,
       "1901000024020000000fc01e00001e00001e01001e020022054e006201090019100000"},
      {"SUM(TRANSPOSE(INDEX(P3:Q4,0,1)))", true, "2502000000030000000fc010c01e00001e010062031d0061530019100000"},
      {"SUM(ROW(INDEX(P3:Q4,,1)))", true, "2502000000030000000fc010c0161e010022031d006201080019100000"},
      {"SUM(ROW(CHOOSE(1,P3:Q4)))", true,
       "1e010019040100040015002502000000030000000fc010c019080300220264006201080019100000"},
      {"SUM(ROW(IF(TRUE,P3:Q4)))", true, "1d01190211002502000000030000000fc010c019080300220201006201080019100000"},
      {"SUM(ROW(INDIRECT(\"P3:Q4\")))", true, "19010000170500500033003a0051003400220194006201080019100000"},
      {"SUM(ROW(INDIRECT(\"P3\")))", true, "1901000017020050003300220194006201080019100000"},
      {"MAX(COLUMN(P3:Q3))", true, "2502000000020000000fc010c06201090042010700"},
      {"SUM(ROW(INDEX(P3:Q4,0,1)))", true, "2502000000030000000fc010c01e00001e010022031d006201080019100000"},
      {"SUM(TRANSPOSE(OFFSET(P3,0,0,2,1)))", true,
       "1901000024020000000fc01e00001e00001e02001e010062054e0061530019100000"},
      {"ROWS(TRANSPOSE(INDEX(P3:Q4,0,1)))", true, "2502000000030000000fc010c01e00001e010062031d00615300414c00"},
      {"ROWS(TRANSPOSE(P3:Q4))", true, "6502000000030000000fc010c0615300414c00"},
      {"COLUMNS(TRANSPOSE(P3:Q4))", true, "6502000000030000000fc010c0615300414d00"},
      {"ROW(INDEX(P3:Q4,0,1))", true, "2502000000030000000fc010c01e00001e010022031d0042010800"},
      {"TRANSPOSE(OFFSET(P3,0,0,2,1))", true, "1901000024020000000fc01e00001e00001e02001e010062054e00415300"},
      {"ABS(ROW(INDEX(P3:Q4,0,1)))", true, "2502000000030000000fc010c01e00001e010022031d0042010800411800"},
      {"ABS(TRANSPOSE(OFFSET(P3,0,0,2,1)))", true,
       "1901000024020000000fc01e00001e00001e02001e010062054e00415300411800"},
      {"ABS(ROWS(TRANSPOSE(P3:Q4)))", true, "6502000000030000000fc010c0615300414c00411800"},
      {"SUMPRODUCT(ROW(P3:P4)*1)", true, "2502000000030000000fc00fc0620108001e0100054201e400"},
      {"SUMPRODUCT(ABS(ROW(P3:P4)))", true, "2502000000030000000fc00fc0620108006118004201e400"},
      {"INDEX(ROW(P3:P4),1)", true, "2502000000030000000fc00fc0620108001e010042021d00"},
      // A one-cell reference, and the direct argument of a forced-array or array parameter, stay unmarked.
      {"SUM(ROW(INDEX(P3:Q4,1,1)))", false, "2502000000030000000fc010c01e01001e010022031d004201080019100000"},
      {"SUM(ROW(OFFSET(P3,0,0)))", false, "1901000024020000000fc01e00001e000022034e004201080019100000"},
      {"SUMPRODUCT(ROW(P3:P4))", false, "2502000000030000000fc00fc0620108004201e400"},
      {"SUMPRODUCT(COLUMN(INDEX(P3:Q4,1,0)))", false, "2502000000030000000fc010c01e01001e000022031d00620109004201e400"},
      {"CORREL(ROW(P3:P4),P3:P4)", false, "2502000000030000000fc00fc0620108006502000000030000000fc00fc0413301"},
      {"ROWS(ROW(P3:P4))", false, "2502000000030000000fc00fc062010800414c00"},
  };
  for (const auto& c : cases) {
    Arena arena;
    parser::Parser p(c.formula, arena);
    const parser::AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << c.formula;
    EXPECT_EQ(formula_is_dynamic_array(*root, NameShapes()), c.dynamic) << c.formula;
    EXPECT_EQ(hex(EncodeOnSheet1(c.formula, PtgRootClass::kValue).rgce), c.rgce) << c.formula;
  }
  // The mark alone where the bytes carry a name index or an array constant, or where OFFSET's height under ROW is
  // still written array class (Excel: value class).
  for (const auto& [formula, dynamic] : std::initializer_list<std::pair<const char*, bool>>{
           {"LET(a,P3:Q4,SUM(ROW(a)))", true},
           {"SUM(ROW(OFFSET(P3,0,0,Z1,1)))", true},
           {"ROWS(TRANSPOSE({1,2;3,4}))", false},
           {"SUMPRODUCT(TRANSPOSE(P3:P4))", true},
           {"MDETERM(TRANSPOSE(P3:Q4))", true},
           {"CORREL(TRANSPOSE(P3:Q3),P3:P4)", true},
           {"SUM(MINVERSE(TRANSPOSE(P3:Q4)))", true},
           {"SUM(TOCOL(COLUMN(P3:Q3)))", false},
           {"AGGREGATE(14,6,ROW(P3:P4),1)", false},
       }) {
    Arena arena;
    parser::Parser p(formula, arena);
    const parser::AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << formula;
    EXPECT_EQ(formula_is_dynamic_array(*root, NameShapes()), dynamic) << formula;
  }
}

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
