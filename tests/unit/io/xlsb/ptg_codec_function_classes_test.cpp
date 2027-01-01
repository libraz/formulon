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

#include "eval/function_registry.h"
#include "eval/tree_walker.h"
#include "gtest/gtest.h"
#include "io/future_functions.h"
#include "io/xlsb/ptg_reader.h"
#include "io/xlsb/ptg_writer.h"
#include "io/xlsb/record_writer.h"
#include "parser/ast.h"
#include "parser/ast_format.h"
#include "parser/formula_prefix.h"
#include "parser/func_id_table.h"
#include "parser/parser.h"
#include "ptg_codec_test_helpers.h"
#include "utils/arena.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {
using namespace ptg_codec_test_support;

/// Bytes from a hex string as captured from a saved book.
std::vector<std::uint8_t> HexBytes(std::string_view hex) {
  std::vector<std::uint8_t> out;
  for (std::size_t i = 0; i + 1 < hex.size(); i += 2) {
    out.push_back(static_cast<std::uint8_t>(std::stoul(std::string(hex.substr(i, 2)), nullptr, 16)));
  }
  return out;
}

TEST(XlsbPtgCodec, VolatileFormulasOpenWithAttrSemi) {
  struct Case {
    const char* formula;
    std::vector<std::uint8_t> rgce;
  };
  const Case cases[] = {
      {"RAND()", {0x19, 0x01, 0x00, 0x00, 0x41, 0x3F, 0x00}},
      {"RAND()+A1", {0x19, 0x01, 0x00, 0x00, 0x41, 0x3F, 0x00, 0x44, 0x00, 0x00, 0x00, 0x00, 0x00, 0xC0, 0x03}},
      {"SUM(A1,RAND())",
       {0x19, 0x01, 0x00, 0x00, 0x24, 0x00, 0x00, 0x00, 0x00, 0x00, 0xC0, 0x41, 0x3F, 0x00, 0x42, 0x02, 0x04, 0x00}},
      {"OFFSET(A1,0,0)", {0x19, 0x01, 0x00, 0x00, 0x24, 0x00, 0x00, 0x00, 0x00, 0x00, 0xC0,
                          0x1E, 0x00, 0x00, 0x1E, 0x00, 0x00, 0x42, 0x03, 0x4E, 0x00}},
      {"A1+1", {0x44, 0x00, 0x00, 0x00, 0x00, 0x00, 0xC0, 0x1E, 0x01, 0x00, 0x03}},
  };
  for (const Case& c : cases) {
    EXPECT_EQ(EncodeOnSheet1(c.formula, PtgRootClass::kValue).rgce, c.rgce) << c.formula;
    EXPECT_EQ(RoundTrip(c.formula), c.formula);
  }
  // A defined name's body is marked the same way (Excel's `MyNow` = NOW()).
  const std::vector<std::uint8_t> name_body = EncodeOnSheet1("NOW()", PtgRootClass::kReference).rgce;
  ASSERT_GE(name_body.size(), 4U);
  EXPECT_EQ(std::vector<std::uint8_t>(name_body.begin(), name_body.begin() + 4),
            (std::vector<std::uint8_t>{0x19, 0x01, 0x00, 0x00}));
}
TEST(XlsbPtgCodec, ArgumentClassesFollowTheParameter) {
  struct Case {
    const char* formula;
    std::vector<std::uint8_t> rgce;
  };
  const Case cases[] = {
      {"ISNUMBER(A1:A3)",
       {0x45, 0x00, 0x00, 0x00, 0x00, 0x02, 0x00, 0x00, 0x00, 0x00, 0xC0, 0x00, 0xC0, 0x41, 0x80, 0x00}},
      {"INDEX(A1:A3,2)", {0x25, 0x00, 0x00, 0x00, 0x00, 0x02, 0x00, 0x00, 0x00, 0x00,
                          0xC0, 0x00, 0xC0, 0x1E, 0x02, 0x00, 0x42, 0x02, 0x1D, 0x00}},
      {"ABS(A1)", {0x44, 0x00, 0x00, 0x00, 0x00, 0x00, 0xC0, 0x41, 0x18, 0x00}},
      {"SUMPRODUCT(A1:A2*2)", {0x65, 0x00, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x00, 0xC0,
                               0x00, 0xC0, 0x1E, 0x02, 0x00, 0x05, 0x42, 0x01, 0xE4, 0x00}},
      {"VLOOKUP(2,A1:A3,1,0)", {0x1E, 0x02, 0x00, 0x25, 0x00, 0x00, 0x00, 0x00, 0x02, 0x00, 0x00, 0x00, 0x00,
                                0xC0, 0x00, 0xC0, 0x1E, 0x01, 0x00, 0x1E, 0x00, 0x00, 0x42, 0x04, 0x66, 0x00}},
      {"IF(A1>0,A2,A3)", {0x44, 0x00, 0x00, 0x00, 0x00, 0x00, 0xC0, 0x1E, 0x00, 0x00, 0x0D, 0x19, 0x02, 0x0B,
                          0x00, 0x24, 0x01, 0x00, 0x00, 0x00, 0x00, 0xC0, 0x19, 0x08, 0x0E, 0x00, 0x24, 0x02,
                          0x00, 0x00, 0x00, 0x00, 0xC0, 0x19, 0x08, 0x03, 0x00, 0x42, 0x03, 0x01, 0x00}},
  };
  for (const Case& c : cases) {
    EXPECT_EQ(EncodeOnSheet1(c.formula, PtgRootClass::kValue).rgce, c.rgce) << c.formula;
  }
}
TEST(XlsbPtgCodec, ParameterClassTailRepeats) {
  EXPECT_EQ(parser::xlsb_parameter_class("SUMPRODUCT", 7), 'F');
  const char sumifs[] = "RRVRVRV";
  for (std::uint32_t i = 0; i < 7U; ++i) {
    EXPECT_EQ(parser::xlsb_parameter_class("sumifs", i), sumifs[i]) << i;
    // Every criteria-pair function takes its later ranges as references too.
    EXPECT_EQ(parser::xlsb_parameter_class("AVERAGEIFS", i), sumifs[i]) << i;
    EXPECT_EQ(parser::xlsb_parameter_class("MAXIFS", i), sumifs[i]) << i;
    EXPECT_EQ(parser::xlsb_parameter_class("MINIFS", i), sumifs[i]) << i;
  }
  EXPECT_EQ(parser::xlsb_parameter_class("ABS", 0), 'V');
  EXPECT_EQ(parser::xlsb_parameter_class("NOT.A.FUNCTION", 3), 'V');
}
TEST(XlsbPtgCodec, ReferenceOperationCalleeMatchesExcelBytes) {
  const EncodedFormula union_call = EncodeOnSheet1("(A1,B1)(1)", PtgRootClass::kValue);
  EXPECT_EQ(union_call.rgce, (std::vector<std::uint8_t>{0x26, 0x00, 0x00, 0x00, 0x00, 0x0F, 0x00, 0x24, 0x00, 0x00,
                                                        0x00, 0x00, 0x00, 0xC0, 0x24, 0x00, 0x00, 0x00, 0x00, 0x01,
                                                        0xC0, 0x10, 0x15, 0x1E, 0x01, 0x00, 0x42, 0x02, 0xFF, 0x00}));
  EXPECT_EQ(union_call.rgcb,
            (std::vector<std::uint8_t>{0x02, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
                                       0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
                                       0x00, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00}));
  const EncodedFormula isect_call = EncodeOnSheet1("(A1:B2 B1:B3)(1)", PtgRootClass::kValue);
  EXPECT_EQ(isect_call.rgce, (std::vector<std::uint8_t>{
                                 0x26, 0x00, 0x00, 0x00, 0x00, 0x1B, 0x00, 0x25, 0x00, 0x00, 0x00, 0x00, 0x01, 0x00,
                                 0x00, 0x00, 0x00, 0xC0, 0x01, 0xC0, 0x25, 0x00, 0x00, 0x00, 0x00, 0x02, 0x00, 0x00,
                                 0x00, 0x01, 0xC0, 0x01, 0xC0, 0x0F, 0x15, 0x1E, 0x01, 0x00, 0x42, 0x02, 0xFF, 0x00}));
  EXPECT_EQ(isect_call.rgcb, (std::vector<std::uint8_t>{0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x01, 0x00,
                                                        0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00}));
  EXPECT_EQ(RoundTrip("(A1,B1)(1)"), "(A1,B1)(1)");
  EXPECT_EQ(RoundTrip("(A1:B2 B1:B3)(1)"), "(A1:B2 B1:B3)(1)");
}
TEST(XlsbPtgCodec, ArrayEvaluationFollowsTheParameterClasses) {
  for (const char* formula : {"A1:A2", "A1:A2*2", "SUM(A1:A2*2)", "COUNTIF(A1:A2,A1:A2)", "AND(A1:A2>0)",
                              "ISNUMBER(A1:A2)", "LEN(A1:A2)", "IF(A1:A2>0,1,0)", "A1:B2 B2:C3"}) {
    Arena arena;
    parser::Parser p(formula, arena);
    const parser::AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << formula;
    EXPECT_TRUE(formula_is_dynamic_array(*root, NameShapes())) << formula;
  }
  for (const char* formula : {"A1", "A1+1", "SUM(A1:A2)", "SUMPRODUCT(A1:A2)", "MATCH(1,A1:A2,0)",
                              "VLOOKUP(1,A1:B2,2,0)", "INDEX(A1:A2,1)", "(A1:A2,B1:B2)", "A1 B1", "ROWS(A1:A2)"}) {
    Arena arena;
    parser::Parser p(formula, arena);
    const parser::AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << formula;
    EXPECT_FALSE(formula_is_dynamic_array(*root, NameShapes())) << formula;
  }
}

// A spill reference or an array at a parameter the function takes whole (TEXTBEFORE's delimiter, TYPE) leaves the
// formula unmarked; an area there, or the same argument where the function lifts, marks it.
TEST(XlsbPtgCodec, WholeArrayParametersTakeASpillUnmarked) {
  auto marks = [](const char* formula) {
    Arena arena;
    parser::Parser p(formula, arena);
    const parser::AstNode* root = p.parse();
    EXPECT_NE(root, nullptr) << formula;
    return root != nullptr && formula_is_dynamic_array(*root, NameShapes());
  };
  for (const char* formula :
       {"TEXTBEFORE(\"a,b\",A1:A2)", "TEXTBEFORE(\"a,b\",A1:A2&\"\")", "TEXTBEFORE(B1#,\",\")", "TYPE(A1:A2)",
        "CHOOSE(B1#,\"x\",\"y\")", "IF(B1#,\"x\",\"y\")", "IFERROR(B1#,0)", "IFNA(B1#,0)", "HYPERLINK(B1#)",
        "HYPERLINK(\"x\",B1#)", "TEXTBEFORE(\"a,b\",\",\",B1#)", "TEXTSPLIT(\"a,b\",B1#)", "XLOOKUP(B1#,A1:A2,A1:A2)",
        "TEXTBEFORE(\"a,b\",INDEX(A1:A2,0))", "TEXTBEFORE(\"a,b\",LET(x,B1#,x))", "TEXTAFTER(\"a,b\",A1:A2)",
        "CHOOSE(A1:A2,\"x\",\"y\")", "IFERROR(A1:A2,0)"}) {
    EXPECT_TRUE(marks(formula)) << formula;
  }
  for (const char* formula :
       {"TEXTBEFORE(\"a,b\",B1#)", "TEXTBEFORE(\"a,b\",SEQUENCE(2))", "TEXTBEFORE(\"a,b\",{\",\",\";\"})",
        "TEXTAFTER(\"a,b\",B1#)", "TEXTAFTER(\"a,b\",SEQUENCE(2))", "TYPE(B1#)", "TYPE(SEQUENCE(2))", "TYPE({1,2})",
        "TEXTBEFORE(\"a,b\",B1#,1)", "TEXTJOIN(B1#,TRUE,\"a\",\"b\")"}) {
    EXPECT_FALSE(marks(formula)) << formula;
  }
}

// Unmarked in Excel 365: an array constant at CHOOSE's index under a call that takes the array whole, and XLOOKUP over
// a one-element array constant (a longer one is still marked). Excel's bytes, with PtgArray's unused field zeroed.
TEST(XlsbPtgCodec, ArrayConstantsExcelKeepsUnmarked) {
  const NameTable names = {{"_xlfn.XLOOKUP", 10U}};
  const struct {
    const char* formula;
    const char* rgce;
  } cases[] = {
      {"XLOOKUP(1,{1},E2)", "230a0000001e0100600000000000000000000000000000240100000004c04204ff00"},
      {"SUM(CHOOSE({1;2},A1,A2))",
       "6000000100000000000000000000001904020006001100"
       "1c00240000000000c019080e00240100000000c0190803002203640019100000"},
      {"NPV(0.1,CHOOSE({1;2},A1:A2,H1:H2))",
       "1f9a9999999999b93f600000010000000000000000000000190402000600170028"
       "0025000000000100000000c000c01908140025000000000100000007c007c0190803002203640042020b00"},
  };
  for (const auto& c : cases) {
    Arena arena;
    parser::Parser p(c.formula, arena);
    const parser::AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << c.formula;
    ASSERT_FALSE(formula_is_dynamic_array(*root, NameShapes())) << c.formula;
    auto encoded = encode_ptgs(*root, {}, {}, names, PtgRootClass::kValue, default_excel_profile().host, std::nullopt,
                               PtgEvaluation::kLegacy);
    ASSERT_TRUE(static_cast<bool>(encoded)) << c.formula << " | " << encoded.error().message();
    EXPECT_EQ(encoded.value().rgce, HexBytes(c.rgce)) << c.formula;
  }
  // Where the array reaches the root or a value parameter, the formula is still marked.
  for (const char* formula : {"CHOOSE({1;2},1,2)", "ABS(CHOOSE({1;2},-1,2))", "XLOOKUP(1,{1;2},E2:E3)"}) {
    Arena arena;
    parser::Parser p(formula, arena);
    const parser::AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << formula;
    EXPECT_TRUE(formula_is_dynamic_array(*root, NameShapes())) << formula;
  }
}

// A call spelled as a built-in calls the built-in even under a LET name of the same spelling: Excel saves it unmarked,
// with the built-in at value class. Excel's bytes.
TEST(XlsbPtgCodec, BuiltinSpellingWinsOverALetBinding) {
  const NameTable names = {{"_xlfn.LAMBDA", 3U}, {"_xlfn.LET", 4U}, {"_xlpm.T", 6U}, {"_xlpm.x", 8U}};
  const struct {
    const char* formula;
    const char* rgce;
  } cases[] = {
      {"LET(T,LAMBDA(x,x),T(5))", "230400000023060000002303000000230800000023080000004203ff001e05004182004204ff00"},
      {"LET(t,\"a\",T(1))", "2304000000230600000017010061001e01004182004204ff00"},
  };
  for (const auto& c : cases) {
    Arena arena;
    parser::Parser p(c.formula, arena);
    const parser::AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << c.formula;
    ASSERT_FALSE(formula_is_dynamic_array(*root, NameShapes())) << c.formula;
    auto encoded = encode_ptgs(*root, {}, {}, names, PtgRootClass::kValue, default_excel_profile().host, std::nullopt,
                               PtgEvaluation::kLegacy);
    ASSERT_TRUE(static_cast<bool>(encoded)) << c.formula << " | " << encoded.error().message();
    EXPECT_EQ(encoded.value().rgce, HexBytes(c.rgce)) << c.formula;
  }
  // A name that is not a built-in still calls the binding.
  Arena arena;
  parser::Parser p("LET(z,TRUE,z(1))", arena);
  const parser::AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  EXPECT_TRUE(formula_is_dynamic_array(*root, NameShapes()));
}

// TYPE takes its argument whole: an array a built-in always returns is not intersected there, so Excel saves these
// unmarked with the call at array class. Excel's bytes, with PtgArray's unused field zeroed.
TEST(XlsbPtgCodec, ArrayReturningCallUnderTypeIsArrayClass) {
  const NameTable names = {{"_xlfn._xlws.SORT", 1U}, {"_xlfn.CHOOSECOLS", 2U}, {"_xlfn.CHOOSEROWS", 3U},
                           {"_xlfn.DROP", 4U},       {"_xlfn.SEQUENCE", 6U},   {"_xlfn.TAKE", 7U},
                           {"_xlfn.UNIQUE", 8U},     {"_xlfn.VSTACK", 9U}};
  const struct {
    const char* formula;
    const char* rgce;
  } cases[] = {
      {"TYPE(TAKE(P3:P4,1))", "23070000002502000000030000000fc00fc01e01006203ff00415600"},
      {"TYPE(TAKE({3;4},1))", "23070000006000000100000000000000000000001e01006203ff00415600"},
      {"TYPE(DROP(P3:P4,1))", "23040000002502000000030000000fc00fc01e01006203ff00415600"},
      {"TYPE(CHOOSEROWS(P3:Q4,1))", "23030000002502000000030000000fc010c01e01006203ff00415600"},
      {"TYPE(CHOOSECOLS({1,2},1))", "23020000006001000000000000000000000000001e01006203ff00415600"},
      {"TYPE(SEQUENCE(3))", "23060000001e03006202ff00415600"},
      {"TYPE(VSTACK(P3:P4))", "23090000002502000000030000000fc00fc06202ff00415600"},
      {"TYPE(UNIQUE(A1:A3))", "230800000065000000000200000000c000c06202ff00415600"},
      {"TYPE(SORT({2;1}))", "23010000006000000100000000000000000000006202ff00415600"},
      {"TYPE(MMULT({1;2},{3,4}))", "60000001000000000000000000000060010000000000000000000000000061a500415600"},
      {"SUM(MMULT({1;2},{3,4}))", "60000001000000000000000000000060010000000000000000000000000061a50019100000"},
  };
  for (const auto& c : cases) {
    Arena arena;
    parser::Parser p(c.formula, arena);
    const parser::AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << c.formula;
    ASSERT_FALSE(formula_is_dynamic_array(*root, NameShapes())) << c.formula;
    EXPECT_TRUE(legacy_intersections(*root, NameShapes()).empty()) << c.formula;
    auto encoded = encode_ptgs(*root, {}, {}, names, PtgRootClass::kValue, default_excel_profile().host, std::nullopt,
                               PtgEvaluation::kLegacy);
    ASSERT_TRUE(static_cast<bool>(encoded)) << c.formula << " | " << encoded.error().message();
    EXPECT_EQ(encoded.value().rgce, HexBytes(c.rgce)) << c.formula;
  }
  // INDEX's result is still intersected there (`TYPE(@INDEX({3;4},1))`).
  Arena arena;
  parser::Parser p("TYPE(INDEX({3;4},1))", arena);
  const parser::AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  EXPECT_EQ(legacy_intersections(*root, NameShapes()).size(), 1U);
}

// A union of several areas has no single value: in a value parameter Excel marks the cell and stores the union behind
// a value-class PtgMemErr #VALUE!; a reference parameter (SUM, INDEX, ISREF) keeps it behind PtgMemArea. Excel's bytes,
// with PtgMemArea's unused field zeroed.
TEST(XlsbPtgCodec, UnionInAValueParameterIsAnError) {
  const std::string u = "25000000000100000007c007c025000000000100000000c000c01015";
  const struct {
    const char* formula;
    bool dynamic;
    std::string rgce;
  } cases[] = {
      {"ABS((H1:H2,A1:A2))", true, "470f0000001b00" + u + "411800"},
      {"LEN((H1:H2,A1:A2))", true, "470f0000001b00" + u + "412000"},
      {"SUM((H1:H2,A1:A2))", false, "26000000001b00" + u + "19100000"},
      {"INDEX((H1:H2,A1:A2),1,1,2)", false, "26000000001b00" + u + "1e01001e01001e020042041d00"},
      {"ISREF((H1:H2,A1:A2))", false, "26000000001b00" + u + "416900"},
  };
  for (const auto& c : cases) {
    Arena arena;
    parser::Parser p(c.formula, arena);
    const parser::AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << c.formula;
    const bool dynamic = formula_is_dynamic_array(*root, NameShapes());
    EXPECT_EQ(dynamic, c.dynamic) << c.formula;
    auto encoded = encode_ptgs(*root, {}, {}, {}, PtgRootClass::kValue, default_excel_profile().host, std::nullopt,
                               dynamic ? PtgEvaluation::kDynamicArray : PtgEvaluation::kLegacy);
    ASSERT_TRUE(static_cast<bool>(encoded)) << c.formula << " | " << encoded.error().message();
    EXPECT_EQ(encoded.value().rgce, HexBytes(c.rgce)) << c.formula;
    // PtgMemArea caches both areas; PtgMemErr caches none.
    const std::vector<std::uint8_t>& rgcb = encoded.value().rgcb;
    if (c.dynamic) {
      EXPECT_TRUE(rgcb.empty()) << c.formula;
    } else {
      ASSERT_GE(rgcb.size(), 4U) << c.formula;
      EXPECT_EQ(std::vector<std::uint8_t>(rgcb.begin(), rgcb.begin() + 4), HexBytes("02000000")) << c.formula;
    }
  }
  // A future function's name token follows the call's first token once a union argument sits behind PtgMemErr:
  // inside that span when the union comes first. Behind PtgMemArea (TAKE) or with no union it comes first.
  const NameTable names = {{"_xlfn.F.DIST.RT", 5U}, {"_xlfn.TAKE", 4U}};
  const struct {
    const char* formula;
    bool dynamic;
    std::string rgce;
  } named[] = {
      {"F.DIST.RT(1,(H1:H2,A1:A2),1)", true, "1e01002305000000470f0000001b00" + u + "1e01004204ff00"},
      {"F.DIST.RT((H1:H2,A1:A2),1,1)", true, "470f00000020002305000000" + u + "1e01001e01004204ff00"},
      {"F.DIST.RT(1,1,(H1:H2,A1:A2))", true, "1e010023050000001e0100470f0000001b00" + u + "4204ff00"},
      {"TAKE((H1:H2,A1:A2),1)", true, "230400000026000000001b00" + u + "1e01004203ff00"},
      {"F.DIST.RT(1,2,3)", false, "23050000001e01001e02001e03004204ff00"},
  };
  for (const auto& c : named) {
    Arena arena;
    parser::Parser p(c.formula, arena);
    const parser::AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << c.formula;
    const bool dynamic = formula_is_dynamic_array(*root, NameShapes());
    EXPECT_EQ(dynamic, c.dynamic) << c.formula;
    auto encoded = encode_ptgs(*root, {}, {}, names, PtgRootClass::kValue, default_excel_profile().host, std::nullopt,
                               dynamic ? PtgEvaluation::kDynamicArray : PtgEvaluation::kLegacy);
    ASSERT_TRUE(static_cast<bool>(encoded)) << c.formula << " | " << encoded.error().message();
    EXPECT_EQ(encoded.value().rgce, HexBytes(c.rgce)) << c.formula;
  }
}

TEST(XlsbPtgCodec, LegacyFormulaIntersectsOperatorOperands) {
  const std::vector<std::uint8_t> area = {0x00, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x00, 0xC0, 0x00, 0xC0};
  auto encode = [](const char* formula, PtgEvaluation evaluation) {
    Arena arena;
    parser::Parser p(formula, arena);
    parser::AstNode* root = p.parse();
    EXPECT_NE(root, nullptr) << formula;
    auto encoded =
        encode_ptgs(*root, {}, {}, {}, PtgRootClass::kValue, default_excel_profile().host, std::nullopt, evaluation);
    EXPECT_TRUE(static_cast<bool>(encoded)) << formula;
    return encoded ? encoded.value().rgce : std::vector<std::uint8_t>{};
  };
  auto with_class = [&area](std::uint8_t area_ptg, std::initializer_list<std::uint8_t> tail) {
    std::vector<std::uint8_t> out = {area_ptg};
    out.insert(out.end(), area.begin(), area.end());
    out.insert(out.end(), tail);
    return out;
  };
  EXPECT_EQ(encode("SUM(A1:A2*2)", PtgEvaluation::kLegacy),
            with_class(0x45, {0x1E, 0x02, 0x00, 0x05, 0x19, 0x10, 0x00, 0x00}));
  EXPECT_EQ(encode("A1:A2*2", PtgEvaluation::kLegacy), with_class(0x45, {0x1E, 0x02, 0x00, 0x05}));
  EXPECT_EQ(encode("SUM(A1:A2*2)", PtgEvaluation::kDynamicArray),
            with_class(0x65, {0x1E, 0x02, 0x00, 0x05, 0x19, 0x10, 0x00, 0x00}));
}
TEST(XlsbPtgCodec, WrittenAtStoresAsSingleCall) {
  const NameTable names = {{"_xlfn.SINGLE", 2U}};
  const std::vector<std::uint8_t> expected = {0x23, 0x02, 0x00, 0x00, 0x00, 0x24, 0x00, 0x00,
                                              0x00, 0x00, 0x00, 0xC0, 0x42, 0x02, 0xFF, 0x00};
  for (const PtgEvaluation evaluation : {PtgEvaluation::kLegacy, PtgEvaluation::kDynamicArray}) {
    Arena arena;
    parser::Parser p("@A1", arena);
    parser::AstNode* root = p.parse();
    ASSERT_NE(root, nullptr);
    auto encoded =
        encode_ptgs(*root, {}, {}, names, PtgRootClass::kValue, default_excel_profile().host, std::nullopt, evaluation);
    ASSERT_TRUE(static_cast<bool>(encoded)) << encoded.error().message();
    EXPECT_EQ(encoded.value().rgce, expected);
  }
}
TEST(XlsbPtgCodec, LegacyFormulaStoresNoImpliedAt) {
  const NameTable names = {{"_xlfn.SINGLE", 2U}};
  auto encode = [&names](const char* formula, PtgEvaluation evaluation) {
    Arena arena;
    parser::Parser p(formula, arena);
    parser::AstNode* root = p.parse();
    EXPECT_NE(root, nullptr) << formula;
    auto encoded =
        encode_ptgs(*root, {}, {}, names, PtgRootClass::kValue, default_excel_profile().host, std::nullopt, evaluation);
    EXPECT_TRUE(static_cast<bool>(encoded)) << formula;
    return encoded ? encoded.value().rgce : std::vector<std::uint8_t>{};
  };
  EXPECT_EQ(encode("SUM(@A1:A2*2)", PtgEvaluation::kLegacy), encode("SUM(A1:A2*2)", PtgEvaluation::kLegacy));
  EXPECT_EQ(encode("@A1:A2", PtgEvaluation::kLegacy), encode("A1:A2", PtgEvaluation::kLegacy));
  EXPECT_NE(encode("SUM(@A1:A2)", PtgEvaluation::kLegacy), encode("SUM(A1:A2)", PtgEvaluation::kLegacy));
  EXPECT_NE(encode("@A1:A2", PtgEvaluation::kLegacyArray), encode("A1:A2", PtgEvaluation::kLegacyArray));
  for (const auto& pair : {std::make_pair("@{1,2}", "{1,2}"), std::make_pair("(@A1:A3)", "(A1:A3)"),
                           std::make_pair("IFERROR(@A1:A3,0)", "IFERROR(A1:A3,0)"),
                           std::make_pair("@TRANSPOSE(@A1:A3)", "TRANSPOSE(A1:A3)")}) {
    EXPECT_EQ(encode(pair.first, PtgEvaluation::kLegacy), encode(pair.second, PtgEvaluation::kLegacy)) << pair.first;
  }
}
// A call over single values is judged alike whether or not an area elsewhere in the formula makes it walk every node.
TEST(XlsbPtgCodec, LegacyIntersectionsOfACallDoNotDependOnAnAreaBesideIt) {
  std::vector<std::string> names;
  eval::default_registry().for_each_name(
      [](std::string_view name, void* ctx) { static_cast<std::vector<std::string>*>(ctx)->emplace_back(name); },
      &names);
  for (const char* const* lazy = eval::lazy_form_names(); *lazy != nullptr; ++lazy) {
    names.emplace_back(*lazy);
  }
  ASSERT_FALSE(names.empty());
  std::size_t intersected = 0;
  for (const std::string& name : names) {
    for (const char* arguments : {"()", "(A1)", "(A1,1)", "(1,A1,-B1)", "(A1,1,1,1)", "(A1,B1,C1,1,1)"}) {
      const std::string call = name + arguments;
      const auto count = [&call](const char* before) -> std::optional<std::size_t> {
        Arena arena;
        const std::string formula = before + call;  // outlives the parser, which only views it
        parser::Parser p(formula, arena);
        const parser::AstNode* root = p.parse();
        if (root == nullptr || !p.errors().empty()) {
          return std::nullopt;
        }
        return legacy_intersections(*root, NameShapes()).size();
      };
      const std::optional<std::size_t> alone = count("0+");
      EXPECT_EQ(alone, count("SUM(D1:D2)+")) << call;
      intersected += alone.value_or(0U);
    }
  }
  EXPECT_GT(intersected, 0U);
}

TEST(XlsbPtgCodec, LegacyIntersectionsFollowExcelsFormula2) {
  // Each listed node's source text, in document order.
  auto listed = [](const char* formula) {
    Arena arena;
    parser::Parser p(formula, arena);
    parser::AstNode* root = p.parse();
    EXPECT_NE(root, nullptr) << formula;
    std::vector<std::string> out;
    if (root != nullptr) {
      for (const parser::AstNode* node : legacy_intersections(*root, NameShapes())) {
        out.emplace_back(
            std::string_view(formula).substr(node->range().start, node->range().end - node->range().start));
      }
    }
    return out;
  };
  using Texts = std::vector<std::string>;
  // An area or array constant in a value slot.
  EXPECT_EQ(listed("{1,2}"), Texts{"{1,2}"});
  EXPECT_EQ(listed("-{1,2}"), Texts{"{1,2}"});
  EXPECT_EQ(listed("{1,2}+1"), Texts{"{1,2}"});
  EXPECT_EQ(listed("(A1:A3)"), Texts{"(A1:A3)"});
  EXPECT_EQ(listed("MAX(A1:A3)+A1:A3"), Texts{"A1:A3"});
  EXPECT_EQ(listed("IFERROR(A1:A3,0)"), Texts{"A1:A3"});
  EXPECT_EQ(listed("SUM(A1:A3*2)"), Texts{"A1:A3"});
  // A call that may return several cells, and what it intersects itself.
  EXPECT_EQ(listed("TRANSPOSE(A1:A3)"), (Texts{"TRANSPOSE(A1:A3)", "A1:A3"}));
  EXPECT_EQ(listed("LET(a,A1:A3,a)"), Texts{"LET(a,A1:A3,a)"});
  EXPECT_EQ(listed("LAMBDA(x,x+1)(2)"), (Texts{"LAMBDA(x,x+1)(2)", "x"}));
  EXPECT_EQ(listed("LAMBDA(x,x)(1)"), Texts{"LAMBDA(x,x)(1)"});
  EXPECT_EQ(listed("CHOOSE(1,A1:A3)"), Texts{"CHOOSE(1,A1:A3)"});
  EXPECT_EQ(listed("INDEX(A1:A3,0)"), Texts{"INDEX(A1:A3,0)"});
  EXPECT_EQ(listed("OFFSET(A1,0,0,2,1)"), Texts{"OFFSET(A1,0,0,2,1)"});
  // Nothing to intersect.
  for (const char* formula :
       {"SUM(A1:A3)", "SUMPRODUCT(A1:A3*1)", "N(A1:A3)", "ISREF(A1:A3)", "SUM((A1,A2))", "(A1,A2)", "INDEX(A1:A3,1)",
        "OFFSET(A1,0,0)", "XLOOKUP(2,A1:A3,A1:A3)", "IFERROR(A1,0)", "LET(x,1,x)", "SUM({1,2})"}) {
    EXPECT_EQ(listed(formula), Texts{}) << formula;
  }
  // A written '@' is listed where Excel shows one, and not inside a body it covers.
  EXPECT_EQ(listed("@LET(a,A1:A3,a)"), Texts{"@LET(a,A1:A3,a)"});
  EXPECT_EQ(listed("@LET(a,A1:A3,@a)"), Texts{});
  // An area under a value slot nested inside an array-class argument is evaluated as an array, so nothing in it is
  // intersected: AGGREGATE's array form reads MATCH's lookup values element by element (Mac Excel 16.115 picks the
  // k-th matching row from such a legacy formula).
  const Texts aggregate = listed("AGGREGATE(15,6,ROW(C4:C19)/((B4:B19=J5)*ISNUMBER(MATCH(C4:C19,H4:H12,0))),2)");
  for (const char* operand : {"C4:C19", "B4:B19", "H4:H12"}) {
    EXPECT_EQ(std::find(aggregate.begin(), aggregate.end(), operand), aggregate.end()) << operand;
  }
  // So is a value-class call written directly in an array-class argument; one in a reference argument is not.
  for (const char* formula : {"MATCH(TRUE,INDEX(ISBLANK(B1:B3),0),0)", "ROWS(FILTER(A1:A3,ISNUMBER(A1:A3)))",
                              "XMATCH(TRUE,ISBLANK(B1:B3))"}) {
    EXPECT_EQ(listed(formula), Texts{}) << formula;
  }
  EXPECT_EQ(listed("SUM(--ISBLANK(B1:B3))"), Texts{"B1:B3"});
  // INDEX over an array with the column omitted may return a row of it.
  for (const char* formula : {"TYPE(INDEX({1;2;3},2))", "TYPE(INDEX(SEQUENCE(3),2))", "TYPE(INDEX(SEQUENCE(1,3),2))",
                              "TYPE(INDEX(UNIQUE(A1:A3),2))"}) {
    const std::string_view text(formula);
    EXPECT_EQ(listed(formula), Texts{std::string(text.substr(5, text.size() - 6))}) << formula;
  }
  for (const char* formula : {"TYPE(INDEX({1;2;3},2,1))", "TYPE(INDEX(SEQUENCE(3),2,1))", "TYPE(INDEX(A1:A3,2))",
                              "ROWS(INDEX(SEQUENCE(3),2))", "ISREF(INDEX(SEQUENCE(3),2))"}) {
    EXPECT_EQ(listed(formula), Texts{}) << formula;
  }
  // OFFSET or INDIRECT over an array argument builds an array of references. A parameter that iterates references in
  // an array context takes it whole; anywhere else that keeps a reference, or outside any array context, the array
  // argument is intersected instead, and a one-cell base then gives one cell.
  EXPECT_EQ(listed("OFFSET(A1:A3,{0;1;2},0)"), (Texts{"OFFSET(A1:A3,{0;1;2},0)", "{0;1;2}"}));
  EXPECT_EQ(listed("OFFSET(A1,{1},0)"), Texts{"{1}"});
  EXPECT_EQ(listed("ABS(OFFSET(A1,{0;2},0))"), Texts{"{0;2}"});
  EXPECT_EQ(listed("ROWS(OFFSET(A1,{0;-1},0))"), Texts{"{0;-1}"});
  EXPECT_EQ(listed("SUMPRODUCT(LEN(CELL(\"address\",OFFSET(A1:A3,{0;1;2},0))))"), Texts{"{0;1;2}"});
  for (const char* formula :
       {"SUM(ROWS(OFFSET(A1:A3,{0;1;2},0)))", "SUM(COUNTIF(OFFSET(A1:A3,,{1,2,3}),\">0\"))",
        "SUM(SUMIF(A1:A3,\">0\",OFFSET(B1:B3,{0;1;2},0)))", "SUM(DSUM(OFFSET(A1:B3,{0;1},0),1,A1:A2))",
        "SUMPRODUCT(LEN(INDIRECT({\"A1\",\"B1\"})))", "ROWS(OFFSET(A1,{0;1},0)*1)"}) {
    EXPECT_EQ(listed(formula), Texts{}) << formula;
  }
  // In a value parameter under an array context the array of references itself is intersected.
  EXPECT_EQ(listed("SUM(ABS(OFFSET(A1,{0;1},0)))"), Texts{"OFFSET(A1,{0;1},0)"});
  EXPECT_EQ(listed("SUM(LEN(INDIRECT({\"A1\",\"B1\"})))"), Texts{"INDIRECT({\"A1\",\"B1\"})"});
  // So it is under TRANSPOSE, whose parameter takes an array only in Excel 365.
  EXPECT_EQ(listed("TRANSPOSE(OFFSET(A1:A3,{0;1;2},0))"),
            (Texts{"TRANSPOSE(OFFSET(A1:A3,{0;1;2},0))", "OFFSET(A1:A3,{0;1;2},0)"}));
  // A computed array argument is intersected at its operands unless a forced-array parameter evaluates it.
  EXPECT_EQ(listed("SUM(ROWS(OFFSET(A1,ROW(A1:A3)-1,0)))"), Texts{"ROW(A1:A3)"});
  EXPECT_EQ(listed("SUMPRODUCT(SUBTOTAL(9,OFFSET(A1,ROW(A1:A3)-1,0)))"), Texts{});
  EXPECT_EQ(listed("SUM(ROWS(OFFSET(A1,A1:A3,0)))"), Texts{"A1:A3"});
  // Every reference argument of AGGREGATE's reference form iterates, as its array form's array does.
  for (const char* formula :
       {"SUM(AGGREGATE(9,0,A1:A2,OFFSET(B1,{0;1},0)))", "SUM(AGGREGATE(14,6,A1:A2,OFFSET(B1,{0;1},0)))"}) {
    EXPECT_EQ(listed(formula), Texts{}) << formula;
  }
  // INDEX and XLOOKUP give one reference, so an array constant they would spread over is intersected.
  EXPECT_EQ(listed("SUM(SUBTOTAL(9,INDEX(A1:B3,0,{1,2})))"), Texts{"{1,2}"});
  EXPECT_EQ(listed("SUM(SUBTOTAL(9,XLOOKUP({1;3},A1:A5,B1:B5)))"), Texts{"{1;3}"});
  EXPECT_EQ(listed("INDEX((A1:A2,C1:C2),1,1,{1,2})"), Texts{"{1,2}"});
  EXPECT_EQ(listed("INDEX((A1:A2,C1:C2),,,2)"), Texts{"INDEX((A1:A2,C1:C2),,,2)"});
  // An array constant is an array where the parameter or the context takes one; the call around it may not be.
  EXPECT_EQ(listed("CHOOSE({1;2},1,2)"), Texts{"CHOOSE({1;2},1,2)"});
  EXPECT_EQ(listed("ABS(CHOOSE({1;2},-1,2))"), Texts{"CHOOSE({1;2},-1,2)"});
  for (const char* formula : {"SUM(CHOOSE({1;2},A1,A2))", "SUM(ABS({-1,-2}))"}) {
    EXPECT_EQ(listed(formula), Texts{}) << formula;
  }
  // ROW and COLUMN give one value to a parameter that takes a single area; a built-in that returns an array gives one
  // to a reference parameter outside an array context.
  EXPECT_EQ(listed("SUM(ROW(A1:A3))"), Texts{"ROW(A1:A3)"});
  EXPECT_EQ(listed("ISREF(ROW(A1:A3))"), Texts{"ROW(A1:A3)"});
  EXPECT_EQ(listed("N(SEQUENCE(3))"), Texts{"SEQUENCE(3)"});
  EXPECT_EQ(listed("SUM(N(FILTER(A1:A3,A1:A3>0)))"), Texts{});
  // A LAMBDA a built-in calls per element is a formula of its own, with parameters that may be ranges.
  EXPECT_EQ(listed("MAP(A1:A2,LAMBDA(x,x))"), Texts{"MAP(A1:A2,LAMBDA(x,x))"});
  EXPECT_EQ(listed("MAP(A1:A2,LAMBDA(x,x+1))"), (Texts{"MAP(A1:A2,LAMBDA(x,x+1))", "x"}));
  EXPECT_EQ(listed("MAP(A1,LAMBDA(x,ROW(x)))"), (Texts{"MAP(A1,LAMBDA(x,ROW(x)))", "ROW(x)"}));
}
TEST(XlsbPtgCodec, BranchingCallsCarryExcelsJumpAttributes) {
  const std::vector<std::uint8_t> a1 = {0x44, 0x00, 0x00, 0x00, 0x00, 0x00, 0xC0};
  const std::vector<std::uint8_t> ref_a1 = {0x24, 0x00, 0x00, 0x00, 0x00, 0x00, 0xC0};
  auto join = [](std::initializer_list<std::vector<std::uint8_t>> parts) {
    std::vector<std::uint8_t> out;
    for (const auto& part : parts) {
      out.insert(out.end(), part.begin(), part.end());
    }
    return out;
  };
  EXPECT_EQ(EncodeOnSheet1("IF(A1,A1,A1)", PtgRootClass::kValue).rgce,
            join({a1,
                  {0x19, 0x02, 0x0B, 0x00},
                  ref_a1,
                  {0x19, 0x08, 0x0E, 0x00},
                  ref_a1,
                  {0x19, 0x08, 0x03, 0x00, 0x42, 0x03, 0x01, 0x00}}));
  EXPECT_EQ(EncodeOnSheet1("CHOOSE(A1,A1,A1,A1,A1)", PtgRootClass::kValue).rgce,
            join({a1,
                  {0x19, 0x04, 0x04, 0x00, 0x0A, 0x00, 0x15, 0x00, 0x20, 0x00, 0x2B, 0x00, 0x36, 0x00},
                  ref_a1,
                  {0x19, 0x08, 0x24, 0x00},
                  ref_a1,
                  {0x19, 0x08, 0x19, 0x00},
                  ref_a1,
                  {0x19, 0x08, 0x0E, 0x00},
                  ref_a1,
                  {0x19, 0x08, 0x03, 0x00, 0x42, 0x05, 0x64, 0x00}}));
  EXPECT_EQ(EncodeOnSheet1("IFERROR(A1,A1)", PtgRootClass::kValue).rgce,
            join({a1, {0x19, 0x80, 0x07, 0x00}, ref_a1, {0x19, 0x08, 0x02, 0x00, 0x41, 0xE0, 0x01}}));
  EXPECT_EQ(RoundTrip("IF(A1>0,CHOOSE(2,A1,B1),IFERROR(1/0,2))"), "IF(A1>0,CHOOSE(2,A1,B1),IFERROR(1/0,2))");
  EXPECT_EQ(EncodeOnSheet1("IF(A1>0,1)", PtgRootClass::kValue).rgce,
            join({a1,
                  {0x1E, 0x00, 0x00, 0x0D, 0x19, 0x02, 0x07, 0x00, 0x1E, 0x01, 0x00, 0x19, 0x08, 0x03, 0x00, 0x42, 0x02,
                   0x01, 0x00}}));
}
TEST(XlsbPtgCodec, ConditionalFormatArrayOperandsCarryArrayClassInward) {
  auto encode = [](const char* formula) {
    Arena arena;
    parser::Parser p(formula, arena);
    parser::AstNode* root = p.parse();
    EXPECT_NE(root, nullptr) << formula;
    auto encoded = encode_ptgs(*root, {"S"}, {}, {}, PtgRootClass::kValue, default_excel_profile().host,
                               PtgBaseCell{5U, 7U}, PtgEvaluation::kConditionalFormat);
    EXPECT_TRUE(static_cast<bool>(encoded)) << formula;
    std::vector<std::uint8_t> rgce = encoded ? encoded.value().rgce : std::vector<std::uint8_t>{};
    if (rgce.size() >= 4U && rgce[0] == 0x19 && rgce[1] == 0x01) {
      rgce.erase(rgce.begin() + 2, rgce.begin() + 4);
    }
    return rgce;
  };
  const std::vector<std::uint8_t> ref_n = {0x00, 0x00, 0x00, 0x00, 0x00, 0xC0};
  auto join = [](std::initializer_list<std::vector<std::uint8_t>> parts) {
    std::vector<std::uint8_t> out;
    for (const auto& part : parts) {
      out.insert(out.end(), part.begin(), part.end());
    }
    return out;
  };
  EXPECT_EQ(
      encode("AND(H6<WEEKDAY(TODAY()))"),
      join({{0x19, 0x01, 0x6C}, ref_n, {0x61, 0xDD, 0x00, 0x62, 0x01, 0x46, 0x00, 0x09, 0x42, 0x01, 0x24, 0x00}}));
  EXPECT_EQ(encode("AND(MONTH(H6)=MONTH(TODAY()),YEAR(H6)=YEAR(TODAY()))"),
            join({{0x19, 0x01, 0x6C},
                  ref_n,
                  {0x61, 0x44, 0x00, 0x61, 0xDD, 0x00, 0x61, 0x44, 0x00, 0x0B, 0x6C},
                  ref_n,
                  {0x61, 0x45, 0x00, 0x61, 0xDD, 0x00, 0x61, 0x45, 0x00, 0x0B, 0x42, 0x02, 0x24, 0x00}}));
  EXPECT_EQ(
      encode("H6<WEEKDAY(TODAY())-1"),
      join({{0x19, 0x01, 0x4C}, ref_n, {0x41, 0xDD, 0x00, 0x42, 0x01, 0x46, 0x00, 0x1E, 0x01, 0x00, 0x04, 0x09}}));
}
// A rule's or a custom validation's token outside a reference-class slot is array class where its slot evaluates as an
// array and value class elsewhere. Mac Excel 16.118 writes the same bytes for a custom validation over E2:E7 added
// through the object model and for a conditional-format rule over E2:E7 in a book it opened and saved.
TEST(XlsbPtgCodec, RuleAndValidationOperandClassesMatchExcel) {
  const struct {
    const char* formula;
    const char* rgce;
  } cases[] = {
      {"IF(B2>20,A2*2,B2)>5",
       "6c00000000fdff1e14000d19020f006c00000000fcff1e02000519080e002c00000000fdff19080300420301001e05000d"},
      {"CHOOSE(2,B2,A2)>1", "1e020019040200060011001c002c00000000fdff19080e002c00000000fcff19080300420364001e01000d"},
      {"AND(A2>2,B2<50)", "6c00000000fcff1e02000d6c00000000fdff1e32000942022400"},
      {"OR(A2=3,NOT(B2>30))", "6c00000000fcff1e03000b6c00000000fdff1e1e000d61260042022500"},
      {"IFERROR(A2/B2,0)>0.05", "6c00000000fcff6c00000000fdff06198003001e00001908020041e0011f9a9999999999a93f0d"},
      {"IFERROR(ROUND(B2,0),0)>15", "6c00000000fdff1e0000611b00198003001e00001908020041e0011e0f000d"},
      {"SUM(A2*B2,1)>30", "6c00000000fcff6c00000000fdff051e0100420204001e1e000d"},
      {"MIN(A2/2,B2)>1", "6c00000000fcff1e0200062c00000000fdff420206001e01000d"},
      {"COUNT(A2&\"\",B2)>1", "6c00000000fcff170000082c00000000fdff420200001e01000d"},
      {"AVERAGE(B2-A2,A2)>5", "6c00000000fdff6c00000000fcff042c00000000fcff420205001e05000d"},
      {"MAX(A2^2,B2)>20", "6c00000000fcff1e0200072c00000000fdff420207001e14000d"},
      {"SUM(A2%,B2)>20", "6c00000000fcff142c00000000fdff420204001e14000d"},
      {"SUM(-B2,A2*3)>0", "6c00000000fdff136c00000000fcff1e030005420204001e00000d"},
      {"IF(A2>2,MAX(A2-1,B2),0)>0",
       "6c00000000fcff1e02000d19021a006c00000000fcff1e0100042c00000000fdff6202070019080a001e000019080300420301001e00000"
       "d"},
      {"AND(SUM(A2,B2)>15,A2<5)", "2c00000000fcff2c00000000fdff620204001e0f000d6c00000000fcff1e05000942022400"},
      {"MAX(ROUND(A2*2,0),B2)>20", "6c00000000fcff1e0200051e0000611b002c00000000fdff420207001e14000d"},
      {"ABS(MIN(B2-A2,0))>0", "6c00000000fdff6c00000000fcff041e0000420206004118001e00000d"},
      {"INT(A2*3)>2", "4c00000000fcff1e0300054119001e02000d"},
      {"A2*B2>10", "4c00000000fcff4c00000000fdff051e0a000d"},
      {"LEN(A2&B2)>2", "4c00000000fcff4c00000000fdff084120001e02000d"},
      {"MOD(A2,2)=0", "4c00000000fcff1e02004127001e00000b"},
      {"IFNA(B2*1,0)>15", "23020000006c00000000fdff1e0100051e00004203ff001e0f000d"},
      {"XOR(A2>2,B2<30)", "23050000006c00000000fcff1e02000d6c00000000fdff1e1e00094203ff00"},
      {"SWITCH(B2,20,TRUE,FALSE)", "23040000006c00000000fdff1e14001d011d004205ff00"},
      {"IFS(B2>30,TRUE,TRUE,FALSE)", "23030000006c00000000fdff1e1e000d1d011d011d004205ff00"},
  };
  const NameTable names = {{"_xlfn.IFNA", 2U}, {"_xlfn.IFS", 3U}, {"_xlfn.SWITCH", 4U}, {"_xlfn.XOR", 5U}};
  for (const auto& c : cases) {
    for (const PtgEvaluation evaluation : {PtgEvaluation::kValidation, PtgEvaluation::kConditionalFormat}) {
      Arena arena;
      parser::Parser p(c.formula, arena);
      const parser::AstNode* root = p.parse();
      ASSERT_NE(root, nullptr) << c.formula;
      auto encoded = encode_ptgs(*root, {}, {}, names, PtgRootClass::kValue, default_excel_profile().host,
                                 PtgBaseCell{1U, 4U}, evaluation);
      ASSERT_TRUE(static_cast<bool>(encoded)) << c.formula << " | " << encoded.error().message();
      EXPECT_EQ(encoded.value().rgce, HexBytes(c.rgce)) << c.formula;
    }
  }
}

TEST(XlsbPtgCodec, ReferenceReturningCallsFollowTheirSlot) {
  auto hex = [](std::string_view formula) {
    std::string out;
    for (const std::uint8_t b : EncodeOnSheet1(formula, PtgRootClass::kValue).rgce) {
      char buf[4];
      std::snprintf(buf, sizeof(buf), "%02x ", b);
      out += buf;
    }
    return out;
  };
  const std::string offset = "19 01 00 00 24 00 00 00 00 00 c0 1e 00 00 1e 00 00 ";
  EXPECT_EQ(hex("ROWS(OFFSET(A1,0,0))"), offset + "22 03 4e 00 41 4c 00 ");
  EXPECT_EQ(hex("ISREF(OFFSET(A1,0,0))"), offset + "22 03 4e 00 41 69 00 ");
  EXPECT_EQ(hex("ABS(OFFSET(A1,0,0))"), offset + "42 03 4e 00 41 18 00 ");
  EXPECT_EQ(hex("OFFSET(A1,0,0)"), offset + "42 03 4e 00 ");
  EXPECT_EQ(hex("SUM(INDEX(A1:C3,1,1))"),
            "25 00 00 00 00 02 00 00 00 00 c0 02 c0 1e 01 00 1e 01 00 22 03 1d 00 19 10 00 00 ");
  EXPECT_EQ(
      hex("AREAS(IF(TRUE,A1,B1))"),
      "1d 01 19 02 0b 00 24 00 00 00 00 00 c0 19 08 0e 00 24 00 00 00 00 01 c0 19 08 03 00 22 03 01 00 41 4b 00 ");
}

// Bytes as Excel 365 saved a spill reference as a `:` operand and as the `#` over an area: PtgName for the hidden
// `_xlfn.ANCHORARRAY`, the anchor operand, then PtgFuncVar over both.
const std::vector<std::uint8_t> kAnchorName = {0x23, 0x01, 0x00, 0x00, 0x00};
const std::vector<std::uint8_t> kRefF1 = {0x24, 0x00, 0x00, 0x00, 0x00, 0x05, 0xC0};
const std::vector<std::uint8_t> kRefD3 = {0x24, 0x02, 0x00, 0x00, 0x00, 0x03, 0xC0};

std::vector<std::uint8_t> Concat(std::initializer_list<std::vector<std::uint8_t>> parts) {
  std::vector<std::uint8_t> out;
  for (const auto& part : parts) {
    out.insert(out.end(), part.begin(), part.end());
  }
  return out;
}

std::vector<std::uint8_t> EncodeWithAnchorName(const char* formula, PtgEvaluation evaluation) {
  const NameTable names = {{"_xlfn.ANCHORARRAY", 1U}};
  Arena arena;
  parser::Parser p(formula, arena);
  parser::AstNode* root = p.parse();
  EXPECT_NE(root, nullptr) << formula;
  EXPECT_TRUE(p.errors().empty()) << formula;
  if (root == nullptr) {
    return {};
  }
  auto encoded =
      encode_ptgs(*root, {}, {}, names, PtgRootClass::kValue, default_excel_profile().host, std::nullopt, evaluation);
  EXPECT_TRUE(static_cast<bool>(encoded)) << formula << " | " << (encoded ? "" : encoded.error().message());
  return encoded ? encoded.value().rgce : std::vector<std::uint8_t>{};
}

// The decoded formula as a workbook reads it: prefixes stripped and storage calls respelled as operators.
std::string DecodeWithAnchorName(const std::vector<std::uint8_t>& rgce) {
  const std::vector<XlsbName> names = {XlsbName{-1, "_xlfn.ANCHORARRAY", true}};
  Arena arena;
  auto decoded = decode_ptgs(ByteSpan{rgce.data(), rgce.size()}, {}, arena, {}, names, {}, {});
  EXPECT_TRUE(static_cast<bool>(decoded)) << (decoded ? "" : decoded.error().message());
  if (!decoded) {
    return "<decode-failed>";
  }
  return parser::spell_storage_operators(parser::strip_storage_prefixes(parser::format_formula(*decoded.value()),
                                                                        &has_storage_prefix, &stored_call_is_builtin));
}

TEST(XlsbPtgCodec, SpillReferenceAsColonOperandMatchesExcelBytes) {
  const std::vector<std::uint8_t> want =
      Concat({{0x49, 0x18, 0x00}, kAnchorName, kRefF1, {0x22, 0x02, 0xFF, 0x00}, kRefD3, {0x11}});
  EXPECT_EQ(EncodeWithAnchorName("F1#:D3", PtgEvaluation::kLegacyArray), want);
  EXPECT_EQ(DecodeWithAnchorName(want), "F1#:D3");
}

TEST(XlsbPtgCodec, SpillOverAnAreaMatchesExcelBytes) {
  const std::vector<std::uint8_t> area = {0x25, 0x00, 0x00, 0x00, 0x00, 0x02, 0x00, 0x00, 0x00, 0x03, 0xC0, 0x05, 0xC0};
  const std::vector<std::uint8_t> want = Concat({kAnchorName, area, {0x42, 0x02, 0xFF, 0x00}});
  EXPECT_EQ(EncodeWithAnchorName("D1:F3#", PtgEvaluation::kLegacyArray), want);
  EXPECT_EQ(DecodeWithAnchorName(want), "D1:F3#");
}

TEST(XlsbPtgCodec, SpillAsAFunctionArgumentMatchesExcelBytes) {
  const std::vector<std::uint8_t> ref_d1 = {0x24, 0x00, 0x00, 0x00, 0x00, 0x03, 0xC0};
  const std::vector<std::uint8_t> want =
      Concat({kAnchorName, ref_d1, {0x22, 0x02, 0xFF, 0x00}, {0x19, 0x10, 0x00, 0x00}});
  EXPECT_EQ(EncodeWithAnchorName("SUM(D1#)", PtgEvaluation::kDynamicArray), want);
  EXPECT_EQ(DecodeWithAnchorName(want), "SUM(D1#)");
}

TEST(XlsbPtgCodec, ParenthesisedSpillAsRightColonOperandMatchesExcelBytes) {
  const std::vector<std::uint8_t> want = Concat({{0x29, 0x19, 0x00},
                                                 kRefD3,
                                                 kAnchorName,
                                                 kRefF1,
                                                 {0x22, 0x02, 0xFF, 0x00, 0x15, 0x11},
                                                 {0x19, 0x10, 0x00, 0x00}});
  EXPECT_EQ(EncodeWithAnchorName("SUM(D3:(F1#))", PtgEvaluation::kDynamicArray), want);
  EXPECT_EQ(DecodeWithAnchorName(want), "SUM(D3:(F1#))");
}

// A spill under a reference parameter of a validation or a rule over E2:E7 keeps reference class, as in a cell.
// Excel's bytes for both.
TEST(XlsbPtgCodec, SpillInAReferenceSlotOfARuleOrValidationIsReferenceClass) {
  const struct {
    const char* formula;
    const char* rgce;
  } cases[] = {
      {"SUM($H$2#)>A2", "2301000000240100000007002202ff00191000004c00000000fcff0d"},
      {"ROWS($H$2#)>A2", "2301000000240100000007002202ff00414c004c00000000fcff0d"},
  };
  for (const auto& c : cases) {
    for (const PtgEvaluation evaluation : {PtgEvaluation::kLegacy, PtgEvaluation::kConditionalFormat}) {
      Arena arena;
      parser::Parser p(c.formula, arena);
      const parser::AstNode* root = p.parse();
      ASSERT_NE(root, nullptr) << c.formula;
      auto encoded = encode_ptgs(*root, {}, {}, {{"_xlfn.ANCHORARRAY", 1U}}, PtgRootClass::kValue,
                                 default_excel_profile().host, PtgBaseCell{1U, 4U}, evaluation);
      ASSERT_TRUE(static_cast<bool>(encoded)) << c.formula << " | " << encoded.error().message();
      EXPECT_EQ(encoded.value().rgce, HexBytes(c.rgce)) << c.formula;
    }
  }
}

// A LET parameter used in a shared or validation body takes the class its slot gives it, as in a cell formula: value
// class under an operator or a value parameter, reference class as LET's result, under a paren or in a reference
// parameter. Excel's bytes for a body loaded from xlsx and saved as xlsb.
TEST(XlsbPtgCodec, LetParameterUseInASharedOrValidationBodyTakesItsSlotClass) {
  const struct {
    const char* formula;
    const char* rgce;
  } cases[] = {
      {"LET(x,A2,x>0)", "230200000023040000002c00000000fdff43040000001e00000d4204ff00"},
      {"LET(x,A2,x*2)", "230200000023040000002c00000000fdff43040000001e0200054204ff00"},
      {"LET(x,A2,x)", "230200000023040000002c00000000fdff23040000004204ff00"},
      {"LET(x,A2,ABS(x))", "230200000023040000002c00000000fdff43040000004118004204ff00"},
      {"LET(x,A2:B2,SUM(x))>0", "230200000023040000002d0000000000000000fdfffeff2304000000191000004204ff001e00000d"},
      {"LET(x,A2,x)+0", "230200000023040000002c00000000fdff23040000004204ff001e000003"},
      {"LET(x,A2,(x))>0", "230200000023040000002c00000000fdff2304000000154204ff001e00000d"},
      {"SUM(LET(x,A2:B2,x))>0", "230200000023040000002d0000000000000000fdfffeff23040000002204ff00191000001e00000d"},
  };
  const NameTable names = {{"_xlfn.LAMBDA", 1U}, {"_xlfn.LET", 2U}, {"_xlpm.r", 3U}, {"_xlpm.x", 4U}};
  for (const auto& c : cases) {
    Arena arena;
    parser::Parser p(c.formula, arena);
    const parser::AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << c.formula;
    auto encoded = encode_ptgs(*root, {}, {}, names, PtgRootClass::kValue, default_excel_profile().host,
                               PtgBaseCell{1U, 3U}, PtgEvaluation::kLegacy);
    ASSERT_TRUE(static_cast<bool>(encoded)) << c.formula << " | " << encoded.error().message();
    EXPECT_EQ(encoded.value().rgce, HexBytes(c.rgce)) << c.formula;
  }
  // The validation body =LET(x,A2,x>0) over E2:E7, as Excel writes it after loading the book from xlsx.
  Arena arena;
  parser::Parser p("LET(x,A2,x>0)", arena);
  const parser::AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  auto encoded = encode_ptgs(*root, {}, {}, {{"_xlfn.LET", 4U}, {"_xlpm.x", 7U}}, PtgRootClass::kValue,
                             default_excel_profile().host, PtgBaseCell{1U, 4U}, PtgEvaluation::kLegacy);
  ASSERT_TRUE(static_cast<bool>(encoded)) << encoded.error().message();
  EXPECT_EQ(encoded.value().rgce, HexBytes("230400000023070000002c00000000fcff43070000001e00000d4204ff00"));
}

// The same uses as Excel writes them in a shared body over D2:D7 (and, one column right, a validation over E2:E7 holds
// the same bytes) and in a rule over E2:E7, where a value slot takes array class.
TEST(XlsbPtgCodec, LetParameterUseInARuleTakesArrayClassInAValueSlot) {
  const struct {
    const char* formula;
    const char* shared;
    const char* rule;
  } cases[] = {
      {"LET(x,A2,-x)", "230100000023020000002c00000000fdff4302000000134204ff00",
       "230100000023020000002c00000000fcff6302000000134204ff00"},
      {"LET(x,A2,x%)", "230100000023020000002c00000000fdff4302000000144204ff00",
       "230100000023020000002c00000000fcff6302000000144204ff00"},
      {"LET(x,A2,x&\"a\")", "230100000023020000002c00000000fdff43020000001701006100084204ff00",
       "230100000023020000002c00000000fcff63020000001701006100084204ff00"},
      {"LET(x,A2,0<x)", "230100000023020000002c00000000fdff1e00004302000000094204ff00",
       "230100000023020000002c00000000fcff1e00006302000000094204ff00"},
      {"LET(x,A2,IF(TRUE,x,0))",
       "230100000023020000002c00000000fdff1d0119020900230200000019080a001e000019080300220301004204ff00",
       "230100000023020000002c00000000fcff1d0119020900230200000019080a001e000019080300220301004204ff00"},
      {"LET(x,A2,IF(FALSE,0,x))",
       "230100000023020000002c00000000fdff1d00190207001e000019080c00230200000019080300220301004204ff00",
       "230100000023020000002c00000000fcff1d00190207001e000019080c00230200000019080300220301004204ff00"},
      {"LET(x,A2,ROUND(x,0))", "230100000023020000002c00000000fdff43020000001e0000411b004204ff00",
       "230100000023020000002c00000000fcff63020000001e0000611b004204ff00"},
      {"LET(x,A2,ROW(x))", "230100000023020000002c00000000fdff2302000000420108004204ff00",
       "230100000023020000002c00000000fcff2302000000620108004204ff00"},
      {"LET(x,A2,INDEX(x,1))", "230100000023020000002c00000000fdff23020000001e010022021d004204ff00",
       "230100000023020000002c00000000fcff23020000001e010022021d004204ff00"},
      {"LET(x,A2,ABS((x)))", "230100000023020000002c00000000fdff4302000000154118004204ff00",
       "230100000023020000002c00000000fcff6302000000156118004204ff00"},
      {"LET(x,A2,LET(y,x,y>0))",
       "230100000023020000002c00000000fdff23010000002303000000230200000043030000001e00000d2204ff004204ff00",
       "230100000023020000002c00000000fcff23010000002303000000230200000063030000001e00000d2204ff004204ff00"},
      {"LET(x,A2,IF(x>0,1,0))",
       "230100000023020000002c00000000fdff43020000001e00000d190207001e010019080a001e000019080300220301004204ff00",
       "230100000023020000002c00000000fcff63020000001e00000d190207001e010019080a001e000019080300220301004204ff00"},
  };
  const NameTable names = {{"_xlfn.LET", 1U}, {"_xlpm.x", 2U}, {"_xlpm.y", 3U}};
  for (const auto& c : cases) {
    Arena arena;
    parser::Parser p(c.formula, arena);
    const parser::AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << c.formula;
    auto shared = encode_ptgs(*root, {}, {}, names, PtgRootClass::kValue, default_excel_profile().host,
                              PtgBaseCell{1U, 3U}, PtgEvaluation::kLegacy);
    ASSERT_TRUE(static_cast<bool>(shared)) << c.formula << " | " << shared.error().message();
    EXPECT_EQ(shared.value().rgce, HexBytes(c.shared)) << c.formula;
    auto rule = encode_ptgs(*root, {}, {}, names, PtgRootClass::kValue, default_excel_profile().host,
                            PtgBaseCell{1U, 4U}, PtgEvaluation::kConditionalFormat);
    ASSERT_TRUE(static_cast<bool>(rule)) << c.formula << " | " << rule.error().message();
    EXPECT_EQ(rule.value().rgce, HexBytes(c.rule)) << c.formula;
  }
}

// Inside a marked formula, a reference-returning call written at reference class takes its value parameters at value
// class; CHOOSE's index is an I parameter and takes array class. Excel's bytes.
TEST(XlsbPtgCodec, ReferenceClassCallStopsTheArrayEvaluationAtItsArguments) {
  const struct {
    const char* formula;
    const char* rgce;
  } cases[] = {
      {"SUM(ROW(OFFSET(P3,0,0,Z1,1)))",
       "1901000024020000000fc01e00001e0000440000000019c01e010022054e006201080019100000"},
      {"SUM(ROW(INDEX(P3:Q4,0,Z1)))", "2502000000030000000fc010c01e0000440000000019c022031d006201080019100000"},
      {"SUM(ROW(CHOOSE(Z1,P3:P4,Q3:Q4)))",
       "640000000019c0190402000600170028002502000000030000000fc00fc01908140025020000000300000010c010c019080300220364006"
       "201080019100000"},
      {"SUM(COLUMN(INDEX(P3:Q4,Z1,0)))", "2502000000030000000fc010c0440000000019c01e000022031d006201090019100000"},
      {"SUM(ROW(OFFSET(P3,Z1,0,2,1)))",
       "1901000024020000000fc0440000000019c01e00001e02001e010022054e006201080019100000"},
  };
  for (const auto& c : cases) {
    Arena arena;
    parser::Parser p(c.formula, arena);
    const parser::AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << c.formula;
    EXPECT_TRUE(formula_is_dynamic_array(*root, NameShapes())) << c.formula;
    auto encoded = encode_ptgs(*root, {}, {}, {}, PtgRootClass::kValue, default_excel_profile().host, std::nullopt,
                               PtgEvaluation::kDynamicArray);
    ASSERT_TRUE(static_cast<bool>(encoded)) << c.formula << " | " << encoded.error().message();
    EXPECT_EQ(encoded.value().rgce, HexBytes(c.rgce)) << c.formula;
  }
}

// INDEX keeps its row, column and area numbers at value class at any class of its own, and INDIRECT at reference
// class stops an enclosing array evaluation like OFFSET. Excel's bytes, with the unused bytes of PtgArray and
// PtgMemArea zeroed.
TEST(XlsbPtgCodec, IndexNumbersAndIndirectArgumentsStayAtValueClass) {
  const struct {
    const char* formula;
    bool dynamic;
    const char* rgce;
  } cases[] = {
      {"SUMPRODUCT(INDEX(P3:Q4,Z1,0))", false, "2502000000030000000fc010c0440000000019c01e000062031d004201e400"},
      {"MMULT(INDEX(P3:Q4,Z1,0),{1;1})", true,
       "2502000000030000000fc010c0440000000019c01e000062031d0060000001000000000000000000000041a500"},
      {"TRANSPOSE(INDEX(P3:Q4,Z1:Z2,0))", true,
       "2502000000030000000fc010c045000000000100000019c019c01e000062031d00415300"},
      {"TRANSPOSE(INDEX((P3:Q4,P6:Q7),1,0,Z2))", true,
       "26000000001b002502000000030000000fc010c02505000000060000000fc010c010151e01001e0000440100000019c062041d0041530"
       "0"},
      {"TRANSPOSE(INDEX(P3:Q4,Z1+0,0))", true, "2502000000030000000fc010c0440000000019c01e0000031e000062031d00415300"},
      {"TRANSPOSE(INDEX(P3:Q4,Z1,0))", true, "2502000000030000000fc010c0440000000019c01e000062031d00415300"},
      {"SUM(ROW(INDIRECT(Z3)))", true, "19010000440200000019c0220194006201080019100000"},
  };
  for (const auto& c : cases) {
    Arena arena;
    parser::Parser p(c.formula, arena);
    const parser::AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << c.formula;
    EXPECT_EQ(formula_is_dynamic_array(*root, NameShapes()), c.dynamic) << c.formula;
    auto encoded = encode_ptgs(*root, {}, {}, {}, PtgRootClass::kValue, default_excel_profile().host, std::nullopt,
                               c.dynamic ? PtgEvaluation::kDynamicArray : PtgEvaluation::kLegacy);
    ASSERT_TRUE(static_cast<bool>(encoded)) << c.formula << " | " << encoded.error().message();
    EXPECT_EQ(encoded.value().rgce, HexBytes(c.rgce)) << c.formula;
  }
}

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
