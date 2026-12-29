//
// Parser and formatter tests for the trim-reference operators `.:`, `:.`
// and `.:.`. Each parses to the one-argument `_TRO_LEADING` /
// `_TRO_TRAILING` / `_TRO_ALL` call Excel stores, over the plain range, and
// prints back in operator form. The `.` they add must not disturb a
// decimal, a defined name or a sheet name that contains one.

#include <algorithm>
#include <cstdint>
#include <iterator>
#include <string>
#include <string_view>
#include <vector>

#include "gtest/gtest.h"
#include "parser/ast.h"
#include "parser/ast_dump.h"
#include "parser/ast_format.h"
#include "parser/ast_format_r1c1.h"
#include "parser/ast_shift.h"
#include "parser/formula_prefix.h"
#include "parser/parse_error.h"
#include "parser/parser.h"
#include "parser/token.h"
#include "parser/tokenizer.h"
#include "utils/arena.h"

namespace formulon {
namespace parser {
namespace {

bool BindsNoBuiltin(ExcelHost /*host*/, std::string_view /*name*/) {
  return false;
}

const StorageBuiltinCallTest kNoBuiltinCalls{&BindsNoBuiltin, ExcelHost::kWin365};

// Parses `src` (with `=`), failing the test on any diagnostic.
const AstNode* ParseOk(Arena& arena, std::string_view src) {
  Parser p(src, arena);
  const AstNode* root = p.parse();
  EXPECT_NE(root, nullptr) << src;
  EXPECT_TRUE(p.errors().empty()) << src;
  return root;
}

// The `_xlfn.` speller the writers apply, reduced to what these formulas call.
std::string SpellForTest(std::string_view name) {
  return name.substr(0, 5) == "_TRO_" ? "_xlfn." + std::string(name) : std::string(name);
}

struct Diag {
  ParseErrorCode code;
  std::uint32_t start;
  std::uint32_t end;
};

// Every diagnostic `src` (with `=`) produces, in report order.
std::vector<Diag> DiagsOf(std::string_view src) {
  Arena arena;
  Parser p(src, arena);
  p.parse();
  std::vector<Diag> out;
  for (const ParseError& e : p.errors()) {
    out.push_back({e.code, e.range.start, e.range.end});
  }
  return out;
}

// `text` followed by every diagnostic as `code@start..end`, for failure messages.
std::string Described(std::string_view text, const std::vector<Diag>& diags) {
  std::string out(text);
  for (const Diag& d : diags) {
    out +=
        " " + std::to_string(static_cast<int>(d.code)) + "@" + std::to_string(d.start) + ".." + std::to_string(d.end);
  }
  return out;
}

// Expects exactly one InvalidRange over [start, end).
void ExpectRefusedAt(std::string_view text, std::uint32_t start, std::uint32_t end) {
  const std::vector<Diag> diags = DiagsOf(text);
  ASSERT_EQ(diags.size(), 1U) << Described(text, diags);
  EXPECT_EQ(diags[0].code, ParseErrorCode::InvalidRange) << Described(text, diags);
  EXPECT_EQ(diags[0].start, start) << Described(text, diags);
  EXPECT_EQ(diags[0].end, end) << Described(text, diags);
}

// Expects exactly one InvalidRange over the last occurrence of the ASCII operator `op`.
void ExpectRefused(const std::string& text, std::string_view op) {
  const std::size_t at = text.rfind(op);
  ASSERT_NE(at, std::string::npos) << text;
  ExpectRefusedAt(text, static_cast<std::uint32_t>(at), static_cast<std::uint32_t>(at + op.size()));
}

// `pattern` with each `@` replaced by `op`.
std::string WithOperator(std::string pattern, std::string_view op) {
  const std::size_t at = pattern.find('@');
  pattern.replace(at, 1, op);
  return pattern;
}

struct TrimCase {
  const char* text;
  TrimRefMode mode;
  const char* range;  // the same range written with a plain `:`
};

constexpr TrimCase kTrimCases[] = {
    {"=A1:.A10", TrimRefMode::Trailing, "=A1:A10"},
    {"=A1.:A10", TrimRefMode::Leading, "=A1:A10"},
    {"=A1.:.A10", TrimRefMode::Both, "=A1:A10"},
    {"=A:.A", TrimRefMode::Trailing, "=A:A"},
    {"=A.:A", TrimRefMode::Leading, "=A:A"},
    {"=A.:.A", TrimRefMode::Both, "=A:A"},
    {"=A:.B", TrimRefMode::Trailing, "=A:B"},
    {"=$A:.$B", TrimRefMode::Trailing, "=$A:$B"},
    {"=1:.1", TrimRefMode::Trailing, "=1:1"},
    {"=1.:3", TrimRefMode::Leading, "=1:3"},
    {"=$1.:.$3", TrimRefMode::Both, "=$1:$3"},
    {"=A1:.C10", TrimRefMode::Trailing, "=A1:C10"},
    {"=$A$1:.$A$10", TrimRefMode::Trailing, "=$A$1:$A$10"},
    {"=Sheet2!A1:.A10", TrimRefMode::Trailing, "=Sheet2!A1:A10"},
    {"='My Sheet'!B2.:D9", TrimRefMode::Leading, "='My Sheet'!B2:D9"},
    {"=Sheet2!A:.A", TrimRefMode::Trailing, "=Sheet2!A:A"},
};

TEST(TrimRefParse, OperatorsParseToTheStoredCallOverThePlainRange) {
  for (const TrimCase& c : kTrimCases) {
    Arena arena;
    const AstNode* root = ParseOk(arena, c.text);
    ASSERT_NE(root, nullptr);
    ASSERT_EQ(trim_ref_call_mode(*root), c.mode) << c.text;
    EXPECT_EQ(root->as_call_name(), trim_ref_function_name(c.mode)) << c.text;
    const AstNode* plain = ParseOk(arena, c.range);
    ASSERT_NE(plain, nullptr);
    EXPECT_EQ(dump_sexpr(root->as_call_arg(0)), dump_sexpr(*plain)) << c.text;
  }
}

TEST(TrimRefParse, FormatterPrintsTheOperatorBack) {
  for (const TrimCase& c : kTrimCases) {
    Arena arena;
    const AstNode* root = ParseOk(arena, c.text);
    ASSERT_NE(root, nullptr);
    EXPECT_EQ("=" + format_formula(*root), c.text);
  }
}

TEST(TrimRefParse, StorageFormIsTheFutureFunctionCall) {
  const struct {
    const char* text;
    const char* stored;
  } cases[] = {
      {"=ROWS(A1:.A10)", "ROWS(_xlfn._TRO_TRAILING(A1:A10))"},
      {"=ROWS(A1.:A10)", "ROWS(_xlfn._TRO_LEADING(A1:A10))"},
      {"=ROWS(A1.:.A10)", "ROWS(_xlfn._TRO_ALL(A1:A10))"},
      {"=ROWS(A:.A)", "ROWS(_xlfn._TRO_TRAILING(A:A))"},
      {"=COLUMNS(1:.1)", "COLUMNS(_xlfn._TRO_TRAILING(1:1))"},
      {"=SUM(Sheet1!A1:.A10)", "SUM(_xlfn._TRO_TRAILING(Sheet1!A1:A10))"},
      {"=ROWS($A$1:.$A$10)", "ROWS(_xlfn._TRO_TRAILING($A$1:$A$10))"},
  };
  for (const auto& c : cases) {
    Arena arena;
    const AstNode* root = ParseOk(arena, c.text);
    ASSERT_NE(root, nullptr);
    EXPECT_EQ(format_formula_storage(*root, &SpellForTest, kNoBuiltinCalls), c.stored) << c.text;
  }
}

TEST(TrimRefParse, StoredCallsReadBackAsOperators) {
  EXPECT_EQ(spell_storage_operators(strip_storage_prefixes("=ROWS(_xlfn._TRO_TRAILING(A1:A10))")), "=ROWS(A1:.A10)");
  EXPECT_EQ(spell_storage_operators("=ROWS(_TRO_TRAILING(A1:A10))"), "=ROWS(A1:.A10)");
  EXPECT_EQ(spell_storage_operators("=ROWS(_TRO_LEADING(A1:A10))"), "=ROWS(A1.:A10)");
  EXPECT_EQ(spell_storage_operators("=ROWS(_TRO_ALL(A1:A10))"), "=ROWS(A1.:.A10)");
  EXPECT_EQ(spell_storage_operators("=ROWS(_TRO_TRAILING(A:A))"), "=ROWS(A:.A)");
  EXPECT_EQ(spell_storage_operators("=COLUMNS(_TRO_TRAILING(1:1))"), "=COLUMNS(1:.1)");
  EXPECT_EQ(spell_storage_operators("=SUM(_TRO_TRAILING(Sheet1!A1:A10))"), "=SUM(Sheet1!A1:.A10)");
  EXPECT_EQ(spell_storage_operators("=ROWS(_TRO_TRAILING($A$1:$A$10))"), "=ROWS($A$1:.$A$10)");
  EXPECT_EQ(spell_storage_operators("=SUM(_TRO_TRAILING(A1:C10))"), "=SUM(A1:.C10)");
}

TEST(TrimRefParse, DotsOutsideTheOperatorKeepTheirMeaning) {
  const struct {
    const char* text;
    const char* sexpr;
  } cases[] = {
      {"=1.5+.5", nullptr},
      {"=1.", nullptr},
      {"={1.5,.5}", nullptr},
      {"=Tax.Rate", "(name Tax.Rate)"},
      {"=Tax.Rate*2", nullptr},
      {"=Sheet.1!A1", nullptr},
      {"=SUM(Sheet.1!A1:A3)", nullptr},
      {"=A1:A10", nullptr},
  };
  for (const auto& c : cases) {
    Arena arena;
    const AstNode* root = ParseOk(arena, c.text);
    ASSERT_NE(root, nullptr);
    EXPECT_EQ(trim_ref_call_mode(*root), TrimRefMode::None) << c.text;
    if (c.sexpr != nullptr) {
      EXPECT_EQ(dump_sexpr(*root), c.sexpr) << c.text;
    }
  }
  Arena arena;
  const AstNode* sheet_dot = ParseOk(arena, "=Sheet.1!A1");
  ASSERT_NE(sheet_dot, nullptr);
  ASSERT_EQ(sheet_dot->kind(), NodeKind::Ref);
  EXPECT_EQ(sheet_dot->as_ref().sheet, "Sheet.1");
  const AstNode* decimal = ParseOk(arena, "=1.5+.5");
  ASSERT_NE(decimal, nullptr);
  ASSERT_EQ(decimal->kind(), NodeKind::BinaryOp);
  EXPECT_DOUBLE_EQ(decimal->as_binary_operand(0).as_literal().as_number(), 1.5);
  EXPECT_DOUBLE_EQ(decimal->as_binary_operand(1).as_literal().as_number(), 0.5);
}

TEST(TrimRefParse, TrimRefInsideLargerExpressions) {
  for (const char* text : {"=SUM(A1.:.A10)", "=ROWS(A1:.C10)&\"x\"&COLUMNS(A1:.C10)", "=-A1:.A3", "=A1:.A3+1",
                           "=INDEX(A:.A,2)", "=LET(r,A1:.A10,ROWS(r))"}) {
    Arena arena;
    const AstNode* root = ParseOk(arena, text);
    ASSERT_NE(root, nullptr);
    EXPECT_EQ("=" + format_formula(*root), text);
  }
}

TEST(TrimRefParse, RelativeShiftMovesTheRangeAndKeepsTheOperator) {
  Arena arena;
  const AstNode* root = ParseOk(arena, "=SUM(A1:.A10)+ROWS($B$2.:C3)+COLUMNS(1:.1)");
  ASSERT_NE(root, nullptr);
  const AstNode* shifted = shift_relative_refs(*root, arena, 1, 1);
  ASSERT_NE(shifted, nullptr);
  EXPECT_EQ(format_formula(*shifted), "SUM(B2:.B11)+ROWS($B$2.:D4)+COLUMNS(2:.2)");
}

// A `#` after the bare right corner applies to the whole trim range, as it does to a `cell:cell` area.
TEST(TrimRefParse, HashAfterTheRightCornerTakesTheWholeTrimRange) {
  const struct {
    const char* text;
    TrimRefMode mode;
    const char* range;
    const char* stored;
  } cases[] = {
      {"=ROWS(A1:.H1#)", TrimRefMode::Trailing, "=A1:H1", "ROWS(ANCHORARRAY(_xlfn._TRO_TRAILING(A1:H1)))"},
      {"=ROWS(A1.:H1#)", TrimRefMode::Leading, "=A1:H1", "ROWS(ANCHORARRAY(_xlfn._TRO_LEADING(A1:H1)))"},
      {"=ROWS(A1.:.H1#)", TrimRefMode::Both, "=A1:H1", "ROWS(ANCHORARRAY(_xlfn._TRO_ALL(A1:H1)))"},
      {"=ROWS($A$1:.B2#)", TrimRefMode::Trailing, "=$A$1:B2", "ROWS(ANCHORARRAY(_xlfn._TRO_TRAILING($A$1:B2)))"},
  };
  for (const auto& c : cases) {
    Arena arena;
    const AstNode* root = ParseOk(arena, c.text);
    ASSERT_NE(root, nullptr);
    const AstNode& spill = root->as_call_arg(0);
    ASSERT_EQ(spill.kind(), NodeKind::SpillRef) << c.text;
    const AstNode* anchor = spill.as_spill_ref_anchor_expr();
    ASSERT_NE(anchor, nullptr) << c.text;
    ASSERT_EQ(trim_ref_call_mode(*anchor), c.mode) << c.text;
    const AstNode* plain = ParseOk(arena, c.range);
    ASSERT_NE(plain, nullptr);
    EXPECT_EQ(dump_sexpr(anchor->as_call_arg(0)), dump_sexpr(*plain)) << c.text;
    EXPECT_EQ("=" + format_formula(*root), c.text);
    EXPECT_EQ(format_formula_storage(*root, &SpellForTest, kNoBuiltinCalls), c.stored) << c.text;
    EXPECT_EQ(spell_storage_operators(strip_storage_prefixes(std::string("=") + c.stored)), c.text);
  }
  Arena arena;
  // Written parentheses stay, spaces around the operator go, and as a right endpoint the spill keeps its own.
  const struct {
    const char* text;
    const char* printed;
  } prints[] = {
      {"=ROWS((A1:.H1)#)", "=ROWS((A1:.H1)#)"},
      {"=ROWS(A1 :. H1#)", "=ROWS(A1:.H1#)"},
      {"=ROWS(C1:(A1:.B2#))", "=ROWS(C1:(A1:.B2#))"},
  };
  for (const auto& p : prints) {
    const AstNode* root = ParseOk(arena, p.text);
    ASSERT_NE(root, nullptr);
    EXPECT_EQ("=" + format_formula(*root), p.printed) << p.text;
  }
  // A stored spill of a trim range that `#` cannot follow bare reads back in parentheses, and parses.
  const struct {
    const char* stored;
    const char* text;
  } loads[] = {
      {"=ROWS(_xlfn.ANCHORARRAY(_xlfn._TRO_TRAILING(Sheet2!A1:B2)))", "=ROWS((Sheet2!A1:.B2)#)"},
      {"=ROWS(_xlfn.ANCHORARRAY(_xlfn._TRO_TRAILING(A:B)))", "=ROWS((A:.B)#)"},
  };
  for (const auto& l : loads) {
    const std::string text = spell_storage_operators(strip_storage_prefixes(l.stored));
    EXPECT_EQ(text, l.text);
    const AstNode* root = ParseOk(arena, text);
    ASSERT_NE(root, nullptr);
    EXPECT_EQ("=" + format_formula(*root), text);
  }
}

TEST(TrimRefRefusal, TrailingAndBothNeedOneA1Token) {
  const char* const patterns[] = {
      "=ROWS(A1@Sheet2!A10)",
      "=ROWS(nmcell@A10)",
      "=ROWS(A1@nmend)",
      "=ROWS(nmrng@A10)",
      "=ROWS(A1@nmrng)",
      "=LET(x,A1,ROWS(x@A10))",
      "=LET(x,A10,ROWS(A1@x))",
      "=LET(rate,A1,ROWS(rate@A10))",
      "=ROWS(Tbl[h]@A10)",
      "=ROWS(A1@Tbl[h])",
      "=ROWS(INDEX(A:A,1)@A10)",
      "=ROWS(OFFSET(A1,1,1)@A10)",
      "=ROWS(CHOOSE(1,A1,B1)@A10)",
      "=ROWS(IF(TRUE,A1,B1)@A10)",
      "=ROWS(A1@INDEX(A:A,10))",
      "=ROWS(A1@OFFSET(A1,1,1))",
      "=ROWS(A1@CHOOSE(1,A10,B10))",
      "=ROWS(A1@IF(TRUE,A10,B10))",
      "=ROWS(Sheet2!A1@nmend)",
      "=ROWS(H1#@A10)",
      "=ROWS(A1@Sheet2!H1#)",
      "=ROWS([Book]Sheet1!A1@nmend)",
  };
  // `.:.` refuses over the `:.` its left side leaves: the name lexer takes the `.` into these left names (`nmcell.`).
  const std::string_view dot_leaves_trailing[] = {"=ROWS(nmcell@A10)", "=ROWS(nmrng@A10)",
                                                  "=LET(rate,A1,ROWS(rate@A10))"};
  for (const char* pattern : patterns) {
    for (const std::string_view op : {":.", ".:."}) {
      const bool joined = op == ".:." && std::find(std::begin(dot_leaves_trailing), std::end(dot_leaves_trailing),
                                                   std::string_view(pattern)) != std::end(dot_leaves_trailing);
      ExpectRefused(WithOperator(pattern, op), joined ? std::string_view(":.") : op);
    }
  }
}

TEST(TrimRefRefusal, SpanHashAfterARefusedTrimReportsOnce) {
  ExpectRefusedAt("=ROWS(A1.:.Sheet2!H1#)", 8, 11);
  const std::string plain = "=SUM(Sheet1:Sheet2!A1#)";
  const std::vector<Diag> plain_diags = DiagsOf(plain);
  ASSERT_EQ(plain_diags.size(), 1U) << Described(plain, plain_diags);
  EXPECT_EQ(plain_diags[0].code, ParseErrorCode::UnsupportedConstruct) << Described(plain, plain_diags);
  const std::string two = "=ROWS(A1:.Sheet1:Sheet2!A10)+Sheet1:Sheet2!B1#";
  const std::vector<Diag> diags = DiagsOf(two);
  ASSERT_EQ(diags.size(), 2U) << Described(two, diags);
  EXPECT_EQ(diags[0].code, ParseErrorCode::InvalidRange) << Described(two, diags);
  EXPECT_EQ(diags[1].code, ParseErrorCode::UnsupportedConstruct) << Described(two, diags);
  EXPECT_EQ(diags[1].start, two.rfind('#')) << Described(two, diags);
}

TEST(TrimRefRefusal, ThreeDPrefixIsRefused) {
  const struct {
    const char* text;
    std::string_view op;
  } cases[] = {
      {"=SUM(Sheet1:Sheet2!A1:.A10)", ":."},       {"=SUM(Sheet1:Sheet2!A1.:.A10)", ".:."},
      {"=SUM(Sheet1:Sheet2!A:.A)", ":."},          {"=ROWS('Sheet1:Sheet2'!A1:.A10)", ":."},
      {"=SUM(A1:.Sheet1:Sheet2!A10)", ":."},       {"=SUM(A1.:.Sheet1:Sheet2!A10)", ".:."},
      {"=SUM([Book]Sheet1:Sheet2!A1:.A10)", ":."},
  };
  for (const auto& c : cases) {
    ExpectRefused(c.text, c.op);
  }
}

TEST(TrimRefRefusal, LeadingRefusedWhenTheLeftCannotTakeTheDot) {
  for (const char* text : {"=ROWS(Tbl[h].:A10)", "=ROWS(H1#.:A10)", "=ROWS(INDEX(A:A,1).:A10)",
                           "=ROWS(OFFSET(A1,1,1).:A10)", "=ROWS(CHOOSE(1,A1,B1).:A10)", "=ROWS(IF(TRUE,A1,B1).:A10)"}) {
    ExpectRefused(text, ".:");
  }
  ExpectRefusedAt("=ROWS((A1).:A10)", 10, 12);
}

TEST(TrimRefRefusal, ChainStartsAtATokenBoundary) {
  for (const char* text : {"=ROWS(A1:B2:.C10)", "=ROWS(Sheet2!A1:B2:.C10)", "=ROWS(A1:B2:.Sheet2!C10)"}) {
    ExpectRefused(text, ":.");
  }
  ExpectRefusedAt("=ROWS(A1:.nmend:C3)", 8, 10);
  ExpectRefused("=ROWS(A1:.B2:.C10)", ":.");
  const struct {
    const char* text;
    const char* sexpr;  // nullptr: acceptance only
  } accepted[] = {
      {"=ROWS(A1:.B2:C10)", "(range (call _TRO_TRAILING (range (ref A1) (ref B2))) (ref C10))"},
      {"=ROWS(A1:.A10:B2)", nullptr},
      {"=ROWS(nmrng:A1:.B10)", nullptr},
  };
  for (const auto& c : accepted) {
    Arena arena;
    const AstNode* root = ParseOk(arena, c.text);
    ASSERT_NE(root, nullptr);
    if (c.sexpr != nullptr) {
      EXPECT_EQ(dump_sexpr(root->as_call_arg(0)), c.sexpr) << c.text;
    }
  }
  Arena arena;
  const AstNode* root = ParseOk(arena, "=nmrng:A1:.B10");
  ASSERT_NE(root, nullptr);
  EXPECT_EQ(dump_sexpr(*root), "(call _TRO_TRAILING (range (name nmrng) (ref A1) (ref B10)))");
}

TEST(TrimRefRefusal, ParenthesisBothDirections) {
  ExpectRefusedAt("=ROWS((A1):.A10)", 10, 12);
  const std::vector<Diag> diags = DiagsOf("=ROWS(A1:.(A10))");
  bool lexer = false;
  for (const Diag& d : diags) {
    EXPECT_NE(d.code, ParseErrorCode::InvalidRange);
    if (d.code == ParseErrorCode::LexerInvalidCharacter) {
      lexer = true;
      EXPECT_EQ(d.start, 9U);
      EXPECT_EQ(d.end, 10U);
    }
  }
  EXPECT_TRUE(lexer);
}

TEST(TrimRefRefusal, RangeIsUtf16) {
  ExpectRefusedAt("='\xF0\x9F\x98\x80'!A1:.nmend", 8, 10);
  ExpectRefusedAt("='\xF0\x9F\x98\x80'!A1:. nmend", 8, 10);
}

TEST(TrimRefParse, ExternalSingleSheetIsATrimRange) {
  const struct {
    const char* text;
    const char* plain;
    TrimRefMode mode;
  } cases[] = {
      {"=[Book]Sheet1!A1:.A10", "=[Book]Sheet1!A1:A10", TrimRefMode::Trailing},
      {"=[Book]Sheet1!A1.:A10", "=[Book]Sheet1!A1:A10", TrimRefMode::Leading},
      {"=[Book]Sheet1!A1.:.A10", "=[Book]Sheet1!A1:A10", TrimRefMode::Both},
      {"=[Book]Sheet1!A:.A", "=[Book]Sheet1!A:A", TrimRefMode::Trailing},
      {"=[Book]Sheet1!1.:1", "=[Book]Sheet1!1:1", TrimRefMode::Leading},
  };
  for (const auto& c : cases) {
    Arena arena;
    const AstNode* root = ParseOk(arena, c.text);
    ASSERT_NE(root, nullptr);
    ASSERT_EQ(trim_ref_call_mode(*root), c.mode) << c.text;
    ASSERT_EQ(root->as_call_arg(0).kind(), NodeKind::ExternalRef) << c.text;
    const AstNode* plain = ParseOk(arena, c.plain);
    ASSERT_NE(plain, nullptr);
    EXPECT_EQ(dump_sexpr(root->as_call_arg(0)), dump_sexpr(*plain)) << c.text;
    EXPECT_EQ("=" + format_formula(*root), c.text);
    EXPECT_EQ(format_formula_storage(*root, &SpellForTest, kNoBuiltinCalls),
              "_xlfn." + std::string(trim_ref_function_name(c.mode)) + "(" +
                  format_formula_storage(*plain, &SpellForTest, kNoBuiltinCalls) + ")")
        << c.text;
  }
}

TEST(TrimRefParse, WhitespaceAroundTheOperatorIsNormalised) {
  const struct {
    const char* spaced;
    const char* plain;
  } cases[] = {
      {"=ROWS(A1 :.A10)", "=ROWS(A1:.A10)"},  {"=ROWS(A1:. A10)", "=ROWS(A1:.A10)"},
      {"=ROWS(A1 :. A10)", "=ROWS(A1:.A10)"}, {"=ROWS(A1 .:A10)", "=ROWS(A1.:A10)"},
      {"=ROWS(A1.: A10)", "=ROWS(A1.:A10)"},
  };
  for (const auto& c : cases) {
    Arena arena;
    const AstNode* spaced = ParseOk(arena, c.spaced);
    const AstNode* plain = ParseOk(arena, c.plain);
    ASSERT_NE(spaced, nullptr);
    ASSERT_NE(plain, nullptr);
    EXPECT_EQ(dump_sexpr(*spaced), dump_sexpr(*plain)) << c.spaced;
    EXPECT_EQ("=" + format_formula(*spaced), c.plain) << c.spaced;
  }
}

TEST(TrimRefParse, UnformedLeadingStillParses) {
  for (const char* text : {"=ROWS(A1.:nmend)", "=ROWS(A1.:Tbl[h])", "=ROWS(A1.:INDEX(A:A,10))", "=ROWS(A1.:Sheet2!A10)",
                           "=LET(x,A10,ROWS(A1.:x))", "=SUM(Sheet1:Sheet2!A1.:A10)", "=ROWS(Sheet2!A1:B2.:C10)",
                           "=ROWS(Sheet2!A1.:nmend)", "=ROWS(x.:A10)", "=ROWS(A1.:(A10))"}) {
    Arena arena;
    EXPECT_NE(ParseOk(arena, text), nullptr) << text;
  }
  Arena arena;
  const AstNode* root = ParseOk(arena, "=ROWS(nmcell.:A10)");
  ASSERT_NE(root, nullptr);
  EXPECT_NE(dump_sexpr(*root).find("(name nmcell.)"), std::string::npos);
}

// True when every trim call under `node` reads back as an operator.
bool TrimCallsAreOperatorForms(const AstNode& node, bool* saw_trim) {
  if (trim_ref_call_mode(node) != TrimRefMode::None) {
    *saw_trim = true;
    if (!trim_ref_operator_form(node)) {
      return false;
    }
  }
  return !any_child_node(node, [&](const AstNode& child) { return !TrimCallsAreOperatorForms(child, saw_trim); });
}

// A formula whose tokens carry a leading `.:` either parses to trim calls that read back as operators or is refused.
void ExpectLeadingFormedOrRefused(const std::string& text) {
  Tokenizer tz(text);
  bool leading = false;
  for (const Token& tok : tz.tokens()) {
    leading = leading ||
              (tok.kind == TokenKind::Colon && (tok.trim == TrimRefMode::Leading || tok.trim == TrimRefMode::Both));
  }
  if (!leading) {
    return;
  }
  Arena arena;
  Parser p(text, arena);
  const AstNode* root = p.parse();
  if (!p.errors().empty()) {
    return;
  }
  ASSERT_NE(root, nullptr) << text;
  bool saw_trim = false;
  EXPECT_TRUE(TrimCallsAreOperatorForms(*root, &saw_trim)) << text;
  EXPECT_TRUE(saw_trim) << text;
}

TEST(TrimRefParse, LeadingOperatorTokensAreFormedOrRefused) {
  std::vector<std::string> corpus;
  for (const TrimCase& c : kTrimCases) {
    corpus.push_back(c.text);
  }
  for (const char* text : {"=ROWS(A1.:nmend)", "=ROWS(A.:nmend)", "=ROWS(A1.:INDEX(A:A,10))", "=ROWS(A1.:Sheet2!A10)",
                           "=ROWS(A1:B2.:C10)", "=ROWS($A$1.:nmend)", "=ROWS(1.:nmend)", "=ROWS($A1.:nmend)",
                           "=ROWS(A1 .:nmend)", "=ROWS(Tbl[h].:A10)", "=ROWS(H1#.:A10)", "=ROWS(INDEX(A:A,1).:A10)",
                           "=ROWS((A1).:A10)", "=ROWS(A1.:A10)", "=ROWS(A1.:.A10)", "=LET(x,A1,ROWS(x.:A10))"}) {
    corpus.push_back(text);
  }
  for (const std::string& text : corpus) {
    ExpectLeadingFormedOrRefused(text);
  }
}

TEST(TrimRefParse, UnformedLeadingIsAName) {
  for (const char* text : {"=ROWS(A1.:nmend)", "=ROWS(A.:nmend)", "=ROWS(A1.:INDEX(A:A,10))", "=ROWS(A1:B2.:C10)"}) {
    Arena arena;
    const AstNode* root = ParseOk(arena, text);
    ASSERT_NE(root, nullptr);
    EXPECT_EQ(trim_ref_call_mode(root->as_call_arg(0)), TrimRefMode::None) << text;
    EXPECT_EQ("=" + format_formula(*root), text) << text;
    EXPECT_EQ(format_formula_storage(*root, &SpellForTest, kNoBuiltinCalls), std::string(text).substr(1)) << text;
    EXPECT_EQ(format_formula_storage(*root, &SpellForTest, kNoBuiltinCalls).find("_TRO_"), std::string::npos) << text;
  }
  Arena arena;
  const AstNode* root = ParseOk(arena, "=ROWS(A1.:nmend)");
  ASSERT_NE(root, nullptr);
  const std::string dump = dump_sexpr(root->as_call_arg(0));
  EXPECT_NE(dump.find("(name A1.)"), std::string::npos) << dump;
  EXPECT_NE(dump.find("(name nmend)"), std::string::npos) << dump;
}

// The printer quotes the sheet after a name-colon, so this row round-trips by printed text rather than verbatim.
TEST(TrimRefParse, UnformedLeadingBeforeASheetQualifiedReferenceRoundTrips) {
  Arena arena;
  const AstNode* root = ParseOk(arena, "=ROWS(A1.:Sheet2!A10)");
  ASSERT_NE(root, nullptr);
  const AstNode* again = ParseOk(arena, "=" + format_formula(*root));
  ASSERT_NE(again, nullptr);
  EXPECT_EQ(format_formula(*again), format_formula(*root));
  EXPECT_NE(dump_sexpr(*root).find("(name A1.)"), std::string::npos) << dump_sexpr(*root);
}

TEST(TrimRefRefusal, UnformedLeadingRefusedWhenTheDotCannotJoin) {
  for (const char* text : {"=ROWS($A$1.:nmend)", "=ROWS(1.:nmend)", "=ROWS($A1.:nmend)", "=ROWS(A1 .:nmend)"}) {
    ExpectRefused(text, ".:");
  }
}

TEST(TrimRefRefusal, LetBoundDottedNameRefused) {
  for (const char* text : {"=LET(x,A1,ROWS(x.:A10))", "=LAMBDA(x,ROWS(x.:A10))(A1)"}) {
    ExpectRefused(text, ".:");
  }
  for (const char* text : {"=LET(x,1,x.+1)", "=LET(X,1,x.+1)"}) {
    const std::string source = text;
    const std::vector<Diag> diags = DiagsOf(source);
    ASSERT_EQ(diags.size(), 1U) << Described(source, diags);
    EXPECT_EQ(diags[0].code, ParseErrorCode::InvalidReference) << Described(source, diags);
    EXPECT_EQ(diags[0].start, source.find(".+")) << Described(source, diags);
    EXPECT_EQ(diags[0].end, source.find(".+") + 1U) << Described(source, diags);
  }
}

TEST(TrimRefParse, UnboundDottedNameAccepted) {
  // Excel: `A.:A10` (column head, cell right) is the name `A.`, stored verbatim.
  for (const char* text : {"=LET(y,1,ROWS(x.:A10))", "=LET(rate,1,ROWS(x.:A10))", "=x.+1", "=ROWS(x.:A10)",
                           "=LET(x,A10,ROWS(A1.:x))", "=ROWS(A.:A10)", "=ROWS(A1.:x)"}) {
    Arena arena;
    EXPECT_NE(ParseOk(arena, text), nullptr) << text;
  }
}

// In `=SUM(Sheet1:Sheet2!A1.:A10)` and `=ROWS(Sheet1:Sheet2!A1.:nmend)` the bare span is a range operator,
// so `Sheet2!A1.` is a qualified name and the chain keeps its dot.
TEST(TrimRefParse, BareSpanBeforeAnUnformedLeadingDotIsARangeChain) {
  Arena arena;
  const AstNode* root = ParseOk(arena, "=ROWS(Sheet1:Sheet2!A1.:A10)");
  ASSERT_NE(root, nullptr);
  const AstNode& chain = root->as_call_arg(0);
  ASSERT_EQ(chain.kind(), NodeKind::RangeOp);
  ASSERT_EQ(chain.as_range_arity(), 3U);
  EXPECT_EQ(chain.as_range_operand(0).kind(), NodeKind::NameRef);
  EXPECT_EQ(chain.as_range_operand(1).kind(), NodeKind::NameRef);
  EXPECT_EQ(chain.as_range_operand(1).as_name_sheet(), "Sheet2");
  EXPECT_EQ(chain.as_range_operand(1).as_name(), "A1.");
  EXPECT_EQ(chain.as_range_operand(2).kind(), NodeKind::Ref);
  EXPECT_TRUE(DiagsOf("=ROWS(Sheet1:Sheet2!A1.:nmend)").empty());
}

TEST(TrimRefFormat, CallSpellingWhenTheOperatorCannotReadBack) {
  for (const char* text : {"=ROWS(_TRO_TRAILING(A1:nmend))", "=_TRO_LEADING(A1:B2:C3)",
                           "=_TRO_ALL(Sheet1:Sheet2!A1:A10)", "=_TRO_TRAILING((A1):A10)"}) {
    Arena arena;
    const AstNode* root = ParseOk(arena, text);
    ASSERT_NE(root, nullptr);
    const std::string printed = "=" + format_formula(*root);
    EXPECT_EQ(printed, text);
    const AstNode* again = ParseOk(arena, printed);
    ASSERT_NE(again, nullptr);
    EXPECT_EQ(dump_sexpr(*again), dump_sexpr(*root)) << text;
    const std::string storage = format_formula_storage(*root, &SpellForTest, kNoBuiltinCalls);
    EXPECT_NE(storage.find("_xlfn._TRO_"), std::string::npos) << text;
    EXPECT_EQ(storage.find(".:"), std::string::npos) << text;
    EXPECT_EQ(storage.find(":."), std::string::npos) << text;
    const std::string r1c1 = format_formula_r1c1(*root, 0, 0);
    EXPECT_NE(r1c1.find("_TRO_"), std::string::npos) << text;
    EXPECT_EQ(r1c1.find(".:"), std::string::npos) << text;
    EXPECT_EQ(r1c1.find(":."), std::string::npos) << text;
  }
  Arena arena;
  const AstNode* external = ParseOk(arena, "=_TRO_TRAILING([Book]Sheet1!A1:A10)");
  ASSERT_NE(external, nullptr);
  EXPECT_EQ("=" + format_formula(*external), "=[Book]Sheet1!A1:.A10");
  EXPECT_EQ(spell_storage_operators("=ROWS(_TRO_TRAILING(A1:nmend))"), "=ROWS(_TRO_TRAILING(A1:nmend))");
}

TEST(FunctionValueParse, StoragePrefixIsDroppedOnIngestion) {
  EXPECT_EQ(strip_storage_prefixes("=TYPE(_xleta.SUM)"), "=TYPE(SUM)");
  EXPECT_EQ(strip_storage_prefixes("=_xlfn.LET(_xlpm.f,_xleta.ABS,_xlpm.f(-2))"), "=LET(f,ABS,f(-2))");
  EXPECT_EQ(strip_storage_prefixes("=CHOOSE(1,_xleta.SUM,_xleta.ABS)(5)"), "=CHOOSE(1,SUM,ABS)(5)");
  EXPECT_EQ(strip_storage_prefixes("=\"_xleta.SUM\""), "=\"_xleta.SUM\"");
}

// A storage prefix with no name after it is an ordinary identifier and is kept,
// so the formula still reads it as an unknown name.
TEST(FunctionValueParse, PrefixWithNoNameAfterItIsKept) {
  EXPECT_EQ(strip_storage_prefixes("=_xlpm.+1"), "=_xlpm.+1");
  EXPECT_EQ(strip_storage_prefixes("=_xleta.+1"), "=_xleta.+1");
  EXPECT_EQ(strip_storage_prefixes("=_xlop.+1"), "=_xlop.+1");
  EXPECT_EQ(strip_storage_prefixes("=_xlfn."), "=_xlfn.");
  EXPECT_EQ(strip_storage_prefixes("=_xlfn._xlws."), "=_xlfn._xlws.");
  EXPECT_EQ(strip_storage_prefixes("=_xleta.SUM+_xlpm."), "=SUM+_xlpm.");
}

TEST(FunctionValueParse, CallOfAComputedFunctionValueParsesAndPrintsBack) {
  for (const char* text : {"=CHOOSE(1,SUM,ABS)(5)", "=IF(TRUE,ABS,SUM)(-3)"}) {
    Arena arena;
    const AstNode* root = ParseOk(arena, text);
    ASSERT_NE(root, nullptr);
    ASSERT_EQ(root->kind(), NodeKind::LambdaCall) << text;
    EXPECT_EQ(root->as_lambda_call_callee().kind(), NodeKind::Call) << text;
    EXPECT_EQ("=" + format_formula(*root), text);
  }
}

TEST(FunctionValueParse, CallOfALetPrintsTheLetBare) {
  const char* text = "=LET(f,LAMBDA(x,x+1),f)(1)";
  Arena arena;
  const AstNode* root = ParseOk(arena, text);
  ASSERT_NE(root, nullptr);
  ASSERT_EQ(root->kind(), NodeKind::LambdaCall);
  EXPECT_EQ(root->as_lambda_call_callee().kind(), NodeKind::LetBinding);
  EXPECT_EQ(root->as_lambda_call_callee().paren_depth(), 0U);
  EXPECT_EQ("=" + format_formula(*root), text);
}

TEST(FunctionValueParse, StorageFormSpellsListedNamesWithTheValuePrefix) {
  Arena arena;
  const AstNode* root = ParseOk(arena, "=LET(f,abs,f(-2))+TYPE(Rate)");
  ASSERT_NE(root, nullptr);
  const AstNode& let = root->as_binary_operand(0);
  const std::vector<const AstNode*> values = {&let.as_let_binding_expr(0)};
  EXPECT_EQ(format_formula_storage(*root, &SpellForTest, kNoBuiltinCalls, nullptr, nullptr, &values),
            "LET(_xlpm.f,_xleta.ABS,_xlpm.f(-2))+TYPE(Rate)");
}

}  // namespace
}  // namespace parser
}  // namespace formulon
