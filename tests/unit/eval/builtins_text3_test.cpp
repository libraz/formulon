//
// End-to-end tests for the third batch of text built-ins: REPLACE,
// REPLACEB, FINDB, SEARCHB, TEXTBEFORE, TEXTAFTER, FIXED, DOLLAR. Each
// test parses a formula source, evaluates the AST through the default
// registry, and asserts the resulting Value. REPLACEB / FINDB / SEARCHB
// are exercised against hiragana (2 DBCS bytes each) to pin the
// multi-byte-character path; DOLLAR pins the exact UTF-8 byte sequence
// including the yen sign prefix `¥` (0xC2 0xA5) so any oracle divergence
// is detectable.

#include <string>
#include <string_view>
#include <utility>

#include "eval/eval_context.h"
#include "eval/function_registry.h"
#include "eval/tree_walker.h"
#include "gtest/gtest.h"
#include "parser/ast.h"
#include "parser/parser.h"
#include "test_eval_helpers.h"
#include "util/test_eval_helpers.h"
#include "utils/arena.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

Value EvalSource(std::string_view src) {
  static thread_local Arena parse_arena;
  static thread_local Arena eval_arena;
  parse_arena.reset();
  eval_arena.reset();
  parser::Parser p(src, parse_arena);
  parser::AstNode* root = p.parse();
  EXPECT_NE(root, nullptr) << "parse failed for: " << src;
  if (root == nullptr) {
    return Value::error(ErrorCode::Name);
  }
  return evaluate(*root, eval_arena, default_registry(), test::mac_context());
}

// ---------------------------------------------------------------------------
// Registry pin: all eight names are registered.
// ---------------------------------------------------------------------------

TEST(BuiltinsText3Registry, AllNamesRegistered) {
  const FunctionRegistry& r = default_registry();
  for (const char* name : {"REPLACE", "REPLACEB", "FINDB", "SEARCHB", "FIXED", "DOLLAR", "USDOLLAR", "HYPERLINK"}) {
    EXPECT_NE(r.lookup(name), nullptr) << "missing registration: " << name;
  }
}

// ---------------------------------------------------------------------------
// REPLACE
// ---------------------------------------------------------------------------

TEST(BuiltinsText3Replace, Middle) {
  const Value v = EvalSource("=REPLACE(\"abcdef\", 2, 3, \"XYZ\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "aXYZef");
}

TEST(BuiltinsText3Replace, StartPastEndAppends) {
  const Value v = EvalSource("=REPLACE(\"abc\", 5, 2, \"XYZ\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "abcXYZ");
}

TEST(BuiltinsText3Replace, EmptyNewText) {
  const Value v = EvalSource("=REPLACE(\"abcdef\", 2, 3, \"\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "aef");
}

TEST(BuiltinsText3Replace, StartOneReplacesPrefix) {
  const Value v = EvalSource("=REPLACE(\"abcdef\", 1, 2, \"X\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "Xcdef");
}

TEST(BuiltinsText3Replace, StartZeroIsValueError) {
  const Value v = EvalSource("=REPLACE(\"abc\", 0, 1, \"X\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsText3Replace, NegativeNumCharsIsValueError) {
  const Value v = EvalSource("=REPLACE(\"abc\", 1, -1, \"X\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

// ---------------------------------------------------------------------------
// REPLACEB (each hiragana = 2 DBCS bytes)
// ---------------------------------------------------------------------------

TEST(BuiltinsText3ReplaceB, HiraganaMiddle) {
  // "あいう" = 3 hiragana (6 DBCS bytes). Replace 2 bytes starting at
  // position 3 (which is the start of "い") with "X": "あXう".
  const Value v = EvalSource("=REPLACEB(\"\xE3\x81\x82\xE3\x81\x84\xE3\x81\x86\", 3, 2, \"X\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "\xE3\x81\x82X\xE3\x81\x86");
}

TEST(BuiltinsText3ReplaceB, HeadPadWhenStartMidChar) {
  // "あい" (DBCS: 1-2 = あ, 3-4 = い). start_byte=2 lands mid-"あ".
  // MIDB-head-pad: prefix becomes " " (replacing "あ"), then budget=2
  // deletes bytes from the rest of "あ" (1 byte) plus 1 byte into "い".
  // That straddles "い" -> tail pad ' '. Result: " " + "X" + " ".
  const Value v = EvalSource("=REPLACEB(\"\xE3\x81\x82\xE3\x81\x84\", 2, 2, \"X\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), " X ");
}

TEST(BuiltinsText3ReplaceB, AnInsertionInsideACharacterEndsTheText) {
  const struct {
    const char* formula;
    const char* expected;
  } kCases[] = {
      {"=REPLACEB(\"あいう\",2,0,\"x\")", " x"},    {"=REPLACEB(\"あいう\",4,0,\"x\")", "あ x"},
      {"=REPLACEB(\"aあい\",3,0,\"x\")", "a x"},    {"=REPLACEB(\"あいう\",2,0,\"\")", " "},
      {"=REPLACEB(\"あabc\",2,0,\"x\")", " x"},     {"=REPLACEB(\"あいう\",2,1,\"x\")", " xいう"},
      {"=REPLACEB(\"あいう\",2,2,\"x\")", " x う"}, {"=REPLACEB(\"あいう\",3,0,\"x\")", "あxいう"},
  };
  for (const auto& c : kCases) {
    const Value v = EvalSource(c.formula);
    ASSERT_TRUE(v.is_text()) << c.formula;
    EXPECT_EQ(v.as_text(), c.expected) << c.formula;
  }
}

TEST(BuiltinsText3ReplaceB, AsciiRoundTripsAsReplace) {
  // ASCII-only input should behave identically to REPLACE.
  const Value v = EvalSource("=REPLACEB(\"abcdef\", 2, 3, \"XYZ\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "aXYZef");
}

TEST(BuiltinsText3ReplaceB, StartZeroIsValueError) {
  const Value v = EvalSource("=REPLACEB(\"abc\", 0, 1, \"X\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsText3ReplaceB, NegativeBytesIsValueError) {
  const Value v = EvalSource("=REPLACEB(\"abc\", 1, -1, \"X\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

// ---------------------------------------------------------------------------
// FINDB
// ---------------------------------------------------------------------------

TEST(BuiltinsText3FindB, Hiragana) {
  // Each hiragana is 2 DBCS bytes: "あ"=1..2, "い"=3..4, "う"=5..6.
  const Value v = EvalSource("=FINDB(\"\xE3\x81\x86\", \"\xE3\x81\x82\xE3\x81\x84\xE3\x81\x86\")");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 5.0);
}

TEST(BuiltinsText3FindB, Ascii) {
  const Value v = EvalSource("=FINDB(\"c\", \"abcdef\")");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 3.0);
}

TEST(BuiltinsText3FindB, NotFoundIsValueError) {
  const Value v = EvalSource("=FINDB(\"z\", \"abcdef\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsText3FindB, EmptyNeedleReturnsStart) {
  const Value v = EvalSource("=FINDB(\"\", \"abc\")");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1.0);
}

TEST(BuiltinsText3FindB, EmptyNeedleWithExplicitStart) {
  const Value v = EvalSource("=FINDB(\"\", \"abc\", 3)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 3.0);
}

TEST(BuiltinsText3FindB, StartZeroIsValueError) {
  const Value v = EvalSource("=FINDB(\"b\", \"abc\", 0)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsText3FindB, CaseSensitive) {
  const Value v = EvalSource("=FINDB(\"B\", \"abc\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

// ---------------------------------------------------------------------------
// SEARCHB
// ---------------------------------------------------------------------------

TEST(BuiltinsText3SearchB, HiraganaWildcard) {
  // "い*" matches "い" onward. "あいう": "い" begins at DBCS 3.
  const Value v = EvalSource("=SEARCHB(\"\xE3\x81\x84*\", \"\xE3\x81\x82\xE3\x81\x84\xE3\x81\x86\")");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 3.0);
}

TEST(BuiltinsText3SearchB, CaseInsensitive) {
  const Value v = EvalSource("=SEARCHB(\"B\", \"abc\")");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsText3SearchB, QuestionMarkWildcard) {
  const Value v = EvalSource("=SEARCHB(\"a?c\", \"xabc\")");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

// ja-JP SEARCHB `?` takes no character of the ja-JP code page beyond ASCII and
// half-width katakana; such a character is skipped or left to `*`.
TEST(BuiltinsText3SearchB, QuestionSkipsCodePageCharacters) {
  const struct {
    const char* formula;
    double position;  // 0 = #VALUE!
  } kCases[] = {
      {"=SEARCHB(\"?\",\"漢ABC\")", 3.0},    {"=SEARCHB(\"?\",\"abc\")", 1.0},  {"=SEARCHB(\"?\",\"漢\")", 0.0},
      {"=SEARCHB(\"?abc\",\"漢abc\")", 0.0}, {"=SEARCHB(\"*?\",\"漢A\")", 1.0}, {"=SEARCHB(\"~?\",\"x?y\")", 2.0},
      {"=SEARCHB(\"?\",\"ｱABC\")", 1.0},     {"=SEARCHB(\"?\",\"é\")", 1.0},    {"=SEARCHB(\"?\",\"漢가\")", 3.0},
  };
  for (const auto& c : kCases) {
    const Value v = EvalSource(c.formula);
    if (c.position == 0.0) {
      ASSERT_TRUE(v.is_error()) << c.formula << " -> " << v.debug_to_string();
      EXPECT_EQ(v.as_error(), ErrorCode::Value) << c.formula;
    } else {
      ASSERT_TRUE(v.is_number()) << c.formula << " -> " << v.debug_to_string();
      EXPECT_EQ(v.as_number(), c.position) << c.formula;
    }
  }
}

TEST(BuiltinsText3SearchB, NotFoundIsValueError) {
  const Value v = EvalSource("=SEARCHB(\"z\", \"abc\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsText3SearchB, EmptyNeedleReturnsStart) {
  const Value v = EvalSource("=SEARCHB(\"\", \"abc\", 2)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

// ---------------------------------------------------------------------------
// TEXTBEFORE
// ---------------------------------------------------------------------------

// The delimiter is a set: the earliest hit of any element wins, the longest at
// one position, and hits never overlap.
TEST(BuiltinsText3TextBeforeAfter, DelimiterSet) {
  struct Case {
    const char* formula;
    const char* text;
  };
  for (const Case& c :
       {Case{"=TEXTAFTER(\"a-b_c\",{\"_\",\"-\"})", "b_c"}, Case{"=TEXTAFTER(\"a-b_c\",{\"-\",\"_\"},2)", "c"},
        Case{"=TEXTBEFORE(\"a-b_c\",{\"-\",\"_\"},-1)", "a-b"}, Case{"=TEXTAFTER(\"abc\",{\"a\",\"ab\"})", "c"},
        Case{"=TEXTAFTER(\"a1b2c\",{2,1})", "b2c"}, Case{"=TEXTAFTER(\"xAy\",{\"a\",\"q\"},,1)", "y"},
        Case{"=TEXTAFTER(\"a-b_c\",{\"-\",\"\"})", "a-b_c"}, Case{"=TEXTBEFORE(\"a-b_c\",{\"-\",\"\"})", ""},
        Case{"=TEXTAFTER(\"a-b\",{\"-\",\"_\"},2,,1)", ""}}) {
    const Value v = EvalSource(c.formula);
    ASSERT_TRUE(v.is_text()) << c.formula;
    EXPECT_EQ(v.as_text(), c.text) << c.formula;
  }
}

TEST(BuiltinsText3TextBeforeAfter, DelimiterSetErrors) {
  struct Case {
    const char* formula;
    ErrorCode code;
  };
  for (const Case& c : {Case{"=TEXTAFTER(\"aab\",{\"a\",\"aa\"},2)", ErrorCode::NA},
                        Case{"=TEXTAFTER(\"a-b\",{\"-\",#DIV/0!,#NUM!})", ErrorCode::Div0},
                        Case{"=TEXTAFTER(\"a-b\",{#N/A,\"-\"})", ErrorCode::NA},
                        Case{"=TEXTAFTER(\"a-b_c\",{\"-\",\"_\"},3)", ErrorCode::NA}}) {
    const Value v = EvalSource(c.formula);
    ASSERT_TRUE(v.is_error()) << c.formula;
    EXPECT_EQ(v.as_error(), c.code) << c.formula;
  }
}

// An empty delimiter matches at the end of a one-unit text and, for a positive
// instance, at the start of a longer one.
TEST(BuiltinsText3TextBeforeAfter, EmptyDelimiterByTextLength) {
  struct Case {
    const char* formula;
    const char* text;
  };
  for (const Case& c : {Case{"=TEXTAFTER(\"x\",\"\",1)", ""}, Case{"=TEXTBEFORE(\"x\",\"\",2)", "x"},
                        Case{"=TEXTAFTER(1,\"\")", ""}, Case{"=TEXTAFTER(\"ab\",\"\",2)", "ab"},
                        Case{"=TEXTBEFORE(\"ab\",\"\",-1)", "ab"}, Case{"=TEXTAFTER(\"abc\",\"\",-1)", ""}}) {
    const Value v = EvalSource(c.formula);
    ASSERT_TRUE(v.is_text()) << c.formula;
    EXPECT_EQ(v.as_text(), c.text) << c.formula;
  }
}

TEST(BuiltinsText3TextBeforeAfter, TextLiftsAndDelimiterDoesNot) {
  const Value v = EvalSource("=TEXTAFTER({\"a-b\";\"c_d\"},{\"-\",\"_\"})");
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 2U);
  ASSERT_EQ(v.as_array_cols(), 1U);
  EXPECT_EQ(v.as_array_cells()[0].as_text(), "b");
  EXPECT_EQ(v.as_array_cells()[1].as_text(), "d");
}

TEST(BuiltinsText3TextBefore, FirstDelimiter) {
  const Value v = EvalSource("=TEXTBEFORE(\"abc-def-ghi\", \"-\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "abc");
}

TEST(BuiltinsText3TextBefore, SecondInstance) {
  const Value v = EvalSource("=TEXTBEFORE(\"abc-def-ghi\", \"-\", 2)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "abc-def");
}

TEST(BuiltinsText3TextBefore, NegativeInstanceLast) {
  const Value v = EvalSource("=TEXTBEFORE(\"abc-def-ghi\", \"-\", -1)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "abc-def");
}

TEST(BuiltinsText3TextBefore, NegativeInstanceKeepsGreedyNonOverlappingHits) {
  // The greedy "aa" hits in "aaaaa" begin at bytes 0 and 2. A reverse
  // search that allowed overlap would incorrectly choose the hit at byte 3.
  const Value v = EvalSource("=TEXTBEFORE(\"aaaaa\", \"aa\", -1)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "aa");

  // The generic negative path must use the same non-overlapping ordering.
  const Value second = EvalSource("=TEXTBEFORE(\"aaaaa\", \"aa\", -2)");
  ASSERT_TRUE(second.is_text());
  EXPECT_EQ(second.as_text(), "");
}

TEST(BuiltinsText3TextBefore, CaseInsensitive) {
  const Value v = EvalSource("=TEXTBEFORE(\"ABC\", \"b\", 1, 1)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "A");
}

TEST(BuiltinsText3TextBefore, MatchEndPositiveInstanceUsesEndSentinel) {
  // match_end=1 with positive instance: only the end-of-text virtual match is
  // active. No actual "-" in "abc", so the Nth=1 match is the end sentinel
  // and TEXTBEFORE returns the full text.
  const Value v = EvalSource("=TEXTBEFORE(\"abc\", \"-\", 1, 0, 1)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "abc");
}

TEST(BuiltinsText3TextBefore, MatchEndNegativeInstanceUsesStartSentinel) {
  // match_end=1 with negative instance: only the start-of-text virtual match
  // is active. The Nth=-1 match from the end is the start sentinel, so
  // TEXTBEFORE returns everything before position 0 = "".
  const Value v = EvalSource("=TEXTBEFORE(\"abc\", \"-\", -1, 0, 1)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "");
}

TEST(BuiltinsText3TextBefore, MatchEndSentinelsKeepLiteralBoundaryRanks) {
  const Value literal_at_start = EvalSource("=TEXTBEFORE(\"-abc\", \"-\", 1, 0, 1)");
  ASSERT_TRUE(literal_at_start.is_text());
  EXPECT_EQ(literal_at_start.as_text(), "");

  const Value sentinel_at_end = EvalSource("=TEXTBEFORE(\"-abc\", \"-\", 2, 0, 1)");
  ASSERT_TRUE(sentinel_at_end.is_text());
  EXPECT_EQ(sentinel_at_end.as_text(), "-abc");
}

TEST(BuiltinsText3TextBefore, NotFoundDefaultIsNA) {
  const Value v = EvalSource("=TEXTBEFORE(\"abc\", \"-\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

TEST(BuiltinsText3TextBefore, IfNotFoundCustom) {
  const Value v = EvalSource("=TEXTBEFORE(\"abc\", \"-\", 1, 0, 0, \"NA\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "NA");
}

TEST(BuiltinsText3TextBefore, InstanceZeroIsValueError) {
  const Value v = EvalSource("=TEXTBEFORE(\"abc-def\", \"-\", 0)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsText3TextBefore, PositiveInstanceOutOfRangeIsNotFound) {
  const Value v = EvalSource("=TEXTBEFORE(\"a-b\", \"-\", 3)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

TEST(BuiltinsText3TextBefore, HugeInstanceUsesNotFoundFallback) {
  const Value v = EvalSource("=TEXTBEFORE(\"a-b\", \"-\", 1E100, 0, 0, \"fallback\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "fallback");
}

TEST(BuiltinsText3TextBefore, MinimumNegativeInstanceDoesNotOverflow) {
  const Value v = EvalSource("=TEXTBEFORE(\"abc\", \"-\", -2147483648)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

// An empty delimiter matches at the start of the text for any positive
// instance and at the end for any negative one (Excel 365).
TEST(BuiltinsText3TextBefore, EmptyDelimiterMatchesAtStartOrEnd) {
  const Value first = EvalSource("=TEXTBEFORE(\"a-b-c\", \"\")");
  ASSERT_TRUE(first.is_text());
  EXPECT_EQ(first.as_text(), "");
  const Value last = EvalSource("=TEXTBEFORE(\"a-b-c\", \"\", -100)");
  ASSERT_TRUE(last.is_text());
  EXPECT_EQ(last.as_text(), "a-b-c");
  const Value match_end = EvalSource("=TEXTBEFORE(\"a-b-c\", \"\", -1, 0, 1)");
  ASSERT_TRUE(match_end.is_text());
  EXPECT_EQ(match_end.as_text(), "a-b-c");
}

TEST(BuiltinsText3TextBefore, EmptyDelimiterInstanceZeroIsValueError) {
  const Value v = EvalSource("=TEXTBEFORE(\"abc\", \"\", 0)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

// The "delimiter cannot fit in text" guard measures length in Excel's own
// unit, not in UTF-8 bytes. "あ" is one character but three bytes, so a byte
// comparison would call it impossible against the two-character "ab" and
// return #VALUE! where Excel reports the ordinary not-found #N/A — which is
// what `if_not_found` and IFNA are there to catch.
TEST(BuiltinsText3TextBefore, MultiByteDelimiterFitsIsNotFound) {
  const Value v = EvalSource("=TEXTBEFORE(\"ab\", \"\xE3\x81\x82\", 1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

TEST(BuiltinsText3TextBefore, MultiByteDelimiterFitsHonoursIfNotFound) {
  const Value v = EvalSource("=TEXTBEFORE(\"ab\", \"\xE3\x81\x82\", 1, 0, 0, \"NA\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "NA");
}

// The guard still fires when the delimiter is genuinely longer: "xy" is two
// characters against the one-character "あ".
TEST(BuiltinsText3TextBefore, DelimiterLongerThanTextIsValueError) {
  const Value v = EvalSource("=TEXTBEFORE(\"\xE3\x81\x82\", \"xy\", 1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsText3TextAfter, MultiByteDelimiterFitsIsNotFound) {
  const Value v = EvalSource("=TEXTAFTER(\"ab\", \"\xE3\x81\x82\", 1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

TEST(BuiltinsText3TextAfter, DelimiterLongerThanTextIsValueError) {
  const Value v = EvalSource("=TEXTAFTER(\"\xE3\x81\x82\", \"xy\", 1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

// ---------------------------------------------------------------------------
// TEXTAFTER
// ---------------------------------------------------------------------------

TEST(BuiltinsText3TextAfter, FirstDelimiter) {
  const Value v = EvalSource("=TEXTAFTER(\"abc-def-ghi\", \"-\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "def-ghi");
}

TEST(BuiltinsText3TextAfter, NegativeInstanceLast) {
  const Value v = EvalSource("=TEXTAFTER(\"abc-def-ghi\", \"-\", -1)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "ghi");
}

TEST(BuiltinsText3TextAfter, MatchEndNegativeInstanceUsesStartSentinel) {
  // match_end=1 with negative instance: only the start-of-text sentinel is
  // active. TEXTAFTER of the start sentinel returns the full text "abc".
  const Value v = EvalSource("=TEXTAFTER(\"abc\", \"-\", -1, 0, 1)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "abc");
}

TEST(BuiltinsText3TextAfter, MatchEndSentinelsKeepLiteralBoundaryRanks) {
  const Value literal_at_end = EvalSource("=TEXTAFTER(\"abc-\", \"-\", -1, 0, 1)");
  ASSERT_TRUE(literal_at_end.is_text());
  EXPECT_EQ(literal_at_end.as_text(), "");

  const Value sentinel_at_start = EvalSource("=TEXTAFTER(\"abc-\", \"-\", -2, 0, 1)");
  ASSERT_TRUE(sentinel_at_start.is_text());
  EXPECT_EQ(sentinel_at_start.as_text(), "abc-");
}

TEST(BuiltinsText3TextAfter, Utf8TextWithAsciiCaseFold) {
  const Value after = EvalSource(
      "=TEXTAFTER(\""
      "\xE3\x81\x82"
      "A"
      "\xE3\x81\x84"
      "B"
      "\xE3\x81\x86"
      "\", \"b\", 1, 1)");
  ASSERT_TRUE(after.is_text());
  EXPECT_EQ(after.as_text(), "\xE3\x81\x86");
}

TEST(BuiltinsText3TextAfter, NotFoundDefaultIsNA) {
  const Value v = EvalSource("=TEXTAFTER(\"abc\", \"-\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

TEST(BuiltinsText3TextAfter, HugeNegativeInstanceUsesNotFoundFallback) {
  const Value v = EvalSource("=TEXTAFTER(\"a-b\", \"-\", -1E100, 0, 0, \"fallback\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "fallback");
}

TEST(BuiltinsText3TextAfter, IfNotFoundCustom) {
  const Value v = EvalSource("=TEXTAFTER(\"abc\", \"-\", 1, 0, 0, \"NA\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "NA");
}

TEST(BuiltinsText3TextAfter, EmptyDelimiterMatchesAtStartOrEnd) {
  const Value first = EvalSource("=TEXTAFTER(\"a-b-c\", \"\")");
  ASSERT_TRUE(first.is_text());
  EXPECT_EQ(first.as_text(), "a-b-c");
  const Value beyond = EvalSource("=TEXTAFTER(\"a-b-c\", \"\", 100)");
  ASSERT_TRUE(beyond.is_text());
  EXPECT_EQ(beyond.as_text(), "a-b-c");
  const Value last = EvalSource("=TEXTAFTER(\"a-b-c\", \"\", -1)");
  ASSERT_TRUE(last.is_text());
  EXPECT_EQ(last.as_text(), "");
  const Value empty_text = EvalSource("=TEXTAFTER(\"\", \"\")");
  ASSERT_TRUE(empty_text.is_text());
  EXPECT_EQ(empty_text.as_text(), "");
}

// ---------------------------------------------------------------------------
// FIXED
// ---------------------------------------------------------------------------

TEST(BuiltinsText3Fixed, PositiveDefaultDecimals) {
  const Value v = EvalSource("=FIXED(1234567.891)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "1,234,567.89");
}

TEST(BuiltinsText3Fixed, PositiveExplicitDecimals) {
  const Value v = EvalSource("=FIXED(1234567.891, 2)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "1,234,567.89");
}

TEST(BuiltinsText3Fixed, ZeroDecimals) {
  const Value v = EvalSource("=FIXED(1234.56, 0)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "1,235");
}

TEST(BuiltinsText3Fixed, RoundsTiesAwayFromZero) {
  EXPECT_EQ(EvalSource("=FIXED(2.5, 0)").as_text(), "3");
  EXPECT_EQ(EvalSource("=FIXED(-2.5, 0)").as_text(), "-3");
}

TEST(BuiltinsText3Fixed, NegativeDecimalsRoundsLeft) {
  const Value v = EvalSource("=FIXED(1234.56, -2)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "1,200");
}

TEST(BuiltinsText3Fixed, NoCommasTrue) {
  const Value v = EvalSource("=FIXED(1234567.891, -3, TRUE)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "1235000");
}

TEST(BuiltinsText3Fixed, NoCommasFalse) {
  const Value v = EvalSource("=FIXED(1234567.891, 2, FALSE)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "1,234,567.89");
}

TEST(BuiltinsText3Fixed, NegativeValue) {
  const Value v = EvalSource("=FIXED(-1234.5, 2)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "-1,234.50");
}

TEST(BuiltinsText3Fixed, DecimalsBeyondCapIsValueError) {
  const Value v = EvalSource("=FIXED(1.5, 200)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsText3Fixed, ErrorPropagates) {
  const Value v = EvalSource("=FIXED(#REF!)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

// ---------------------------------------------------------------------------
// DOLLAR
// ---------------------------------------------------------------------------

TEST(BuiltinsText3Dollar, PositiveYenSign) {
  // ja-JP default decimals = 0, so 1234.5 rounds to 1235.
  const Value v = EvalSource("=DOLLAR(1234.5)");
  ASSERT_TRUE(v.is_text());
  // UTF-8: "¥1,235" = 0xC2 0xA5 + "1,235"
  EXPECT_EQ(v.as_text(), std::string("\xC2\xA5"
                                     "1,235"));
}

TEST(BuiltinsText3Dollar, NegativeMinusSign) {
  // ja-JP renders negatives as "¥-1,235" (literal '-' inside the prefix),
  // not "($1,234.56)" parens like en-US. Default decimals = 0.
  const Value v = EvalSource("=DOLLAR(-1234.5)");
  ASSERT_TRUE(v.is_text());
  // UTF-8: "¥-1,235"
  EXPECT_EQ(v.as_text(), std::string("\xC2\xA5"
                                     "-1,235"));
}

TEST(BuiltinsText3Dollar, Zero) {
  const Value v = EvalSource("=DOLLAR(0)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), std::string("\xC2\xA5"
                                     "0"));
}

TEST(BuiltinsText3Dollar, ExplicitTwoDecimals) {
  // Explicit decimals argument is honoured verbatim.
  const Value v = EvalSource("=DOLLAR(1234.5, 2)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), std::string("\xC2\xA5"
                                     "1,234.50"));
}

TEST(BuiltinsText3Dollar, ZeroDecimals) {
  const Value v = EvalSource("=DOLLAR(1234.5, 0)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), std::string("\xC2\xA5"
                                     "1,235"));
}

TEST(BuiltinsText3Dollar, NegativeDecimals) {
  // DOLLAR(1234.5, -2) rounds to 1200 first, then formats without fraction.
  const Value v = EvalSource("=DOLLAR(1234.5, -2)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), std::string("\xC2\xA5"
                                     "1,200"));
}

TEST(BuiltinsText3Dollar, DecimalsBeyondCapIsValueError) {
  const Value v = EvalSource("=DOLLAR(1.5, 200)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsText3Dollar, ErrorPropagates) {
  const Value v = EvalSource("=DOLLAR(#REF!)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

// A value that display-rounds to zero keeps its sign (Mac Excel 365).
TEST(BuiltinsText3Dollar, RoundedToZeroKeepsTheSign) {
  const Value v = EvalSource("=DOLLAR(-0.001, 2)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), std::string("\xC2\xA5"
                                     "-0.00"));
}

// ---------------------------------------------------------------------------
// USDOLLAR: DOLLAR's kernel with `$`, two default decimals and parenthesised
// negatives, whatever the locale (Mac Excel 365 ja-JP).
// ---------------------------------------------------------------------------

void ExpectUsDollar(const char* src, const char* want) {
  const Value v = EvalSource(src);
  ASSERT_TRUE(v.is_text()) << src;
  EXPECT_EQ(v.as_text(), want) << src;
}

TEST(BuiltinsText3UsDollar, FormatsInUsDollars) {
  ExpectUsDollar("=USDOLLAR(1234.5,2)", "$1,234.50");
  ExpectUsDollar("=USDOLLAR(1234.5)", "$1,234.50");
  ExpectUsDollar("=USDOLLAR(0)", "$0.00");
  ExpectUsDollar("=USDOLLAR(1E+15,2)", "$1,000,000,000,000,000.00");
  ExpectUsDollar("=USDOLLAR(\"12\",1)", "$12.0");
  ExpectUsDollar("=USDOLLAR(TRUE)", "$1.00");
  ExpectUsDollar("=USDOLLAR(1234.5,2.9)", "$1,234.50");
}

TEST(BuiltinsText3UsDollar, NegativesAreParenthesised) {
  ExpectUsDollar("=USDOLLAR(-1234.5,2)", "($1,234.50)");
  ExpectUsDollar("=USDOLLAR(-1234.5)", "($1,234.50)");
  ExpectUsDollar("=USDOLLAR(-1234.5,-1)", "($1,230)");
}

TEST(BuiltinsText3UsDollar, Rounding) {
  ExpectUsDollar("=USDOLLAR(1234.567,-2)", "$1,200");
  ExpectUsDollar("=USDOLLAR(0.5,0)", "$1");
  ExpectUsDollar("=USDOLLAR(2.5,0)", "$3");
  // Display rounding to zero keeps the sign; rounding left of the point
  // first does not.
  ExpectUsDollar("=USDOLLAR(-0.001,2)", "($0.00)");
  ExpectUsDollar("=USDOLLAR(-0.4,0)", "($0)");
  ExpectUsDollar("=USDOLLAR(-4,-1)", "$0");
  ExpectUsDollar("=USDOLLAR(0.001,2)", "$0.00");
}

TEST(BuiltinsText3UsDollar, Errors) {
  for (const auto& [src, want] : {std::pair<const char*, ErrorCode>{"=USDOLLAR(1,128)", ErrorCode::Value},
                                  {"=USDOLLAR(\"abc\")", ErrorCode::Value},
                                  {"=USDOLLAR(1/0)", ErrorCode::Div0}}) {
    const Value v = EvalSource(src);
    ASSERT_TRUE(v.is_error()) << src;
    EXPECT_EQ(v.as_error(), want) << src;
  }
}

// ---------------------------------------------------------------------------
// HYPERLINK
// ---------------------------------------------------------------------------

TEST(BuiltinsText3Hyperlink, OneArgReturnsLink) {
  const Value v = EvalSource("=HYPERLINK(\"http://example.com\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "http://example.com");
}

TEST(BuiltinsText3Hyperlink, TwoArgReturnsFriendlyName) {
  const Value v = EvalSource("=HYPERLINK(\"http://example.com\", \"Click here\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "Click here");
}

TEST(BuiltinsText3Hyperlink, EmptyFriendlyNameWins) {
  // An explicit "" as friendly_name beats the link, matching Excel's
  // two-arg semantics (the caller asked for the friendly name branch).
  const Value v = EvalSource("=HYPERLINK(\"http://example.com\", \"\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "");
}

TEST(BuiltinsText3Hyperlink, NumericLinkCoercesToText) {
  const Value v = EvalSource("=HYPERLINK(123)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "123");
}

TEST(BuiltinsText3Hyperlink, NumericFriendlyPreservesType) {
  // Mac Excel preserves the friendly_name's Value variant; a numeric
  // argument yields a number, not a text rendering.
  const Value v = EvalSource("=HYPERLINK(\"x\", 42)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 42.0);
}

TEST(BuiltinsText3Hyperlink, BooleanFriendlyPreservesType) {
  const Value v = EvalSource("=HYPERLINK(\"x\", TRUE)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(BuiltinsText3Hyperlink, ErrorInLinkPropagates) {
  const Value v = EvalSource("=HYPERLINK(1/0)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(BuiltinsText3Fixed, DecimalsSnapToNearInteger) {
  EXPECT_EQ(EvalSource("=FIXED(1.23456,1.9999999)").as_text(), "1.23");
  EXPECT_EQ(EvalSource("=FIXED(1.23456,1.999999)").as_text(), "1.2");
}

TEST(BuiltinsText3Dollar, DecimalsSnapToNearInteger) {
  EXPECT_EQ(EvalSource("=DOLLAR(1.23456,1.9999999)").as_text(),
            "\xC2\xA5"
            "1.23");
}

// ---------------------------------------------------------------------------
// Omitted arguments take the documented default; a blank reference does not.
// ---------------------------------------------------------------------------

void ExpectTextResult(const Value& v, std::string_view expected, std::string_view formula) {
  ASSERT_TRUE(v.is_text()) << formula << ": " << v.debug_to_string();
  EXPECT_EQ(v.as_text(), expected) << formula;
}

void ExpectErrorResult(const Value& v, ErrorCode expected, std::string_view formula) {
  ASSERT_TRUE(v.is_error()) << formula << ": " << v.debug_to_string();
  EXPECT_EQ(v.as_error(), expected) << formula;
}

Value EvalWithBlankA99(std::string_view src) {
  static const Workbook wb = Workbook::create();
  return formulon::test::EvalSourceIn(src, wb, wb.sheet(0));
}

TEST(BuiltinsText3OmittedArgs, TextBeforeOmittedInstanceIsOne) {
  ExpectTextResult(EvalSource("=TEXTBEFORE(\"xAy\",\"A\",,0)"), "x", "TEXTBEFORE omitted instance");
}

TEST(BuiltinsText3OmittedArgs, TextAfterOmittedInstanceIsOne) {
  ExpectTextResult(EvalSource("=TEXTAFTER(\"xAy\",\"A\",,0)"), "y", "TEXTAFTER omitted instance");
}

TEST(BuiltinsText3OmittedArgs, TextAfterOmittedInstanceAndMatchModeWithMatchEnd) {
  ExpectTextResult(EvalSource("=TEXTAFTER(\"xAyAz\",\"A\",,,1)"), "yAz", "TEXTAFTER omitted instance and mode");
  ExpectTextResult(EvalSource("=TEXTBEFORE(\"xAyAz\",\"A\",,,1)"), "x", "TEXTBEFORE omitted instance and mode");
}

TEST(BuiltinsText3OmittedArgs, TextBeforeOmittedMiddleSlotsKeepIfNotFound) {
  ExpectTextResult(EvalSource("=TEXTBEFORE(\"xAy\",\"a\",,,,\"nf\")"), "nf", "TEXTBEFORE omitted middle slots");
}

TEST(BuiltinsText3OmittedArgs, OmittedIfNotFoundIsNaAndBlankReferenceIsEmptyText) {
  ExpectErrorResult(EvalSource("=TEXTBEFORE(\"abc\",\"x\",,,,)"), ErrorCode::NA, "TEXTBEFORE omitted if_not_found");
  ExpectErrorResult(EvalSource("=TEXTAFTER(\"abc\",\"x\",1,0,0,)"), ErrorCode::NA, "TEXTAFTER omitted if_not_found");
  ExpectTextResult(EvalWithBlankA99("=TEXTBEFORE(\"abc\",\"x\",,,,A99)"), "", "TEXTBEFORE blank if_not_found");
  ExpectTextResult(EvalWithBlankA99("=TEXTAFTER(\"abc\",\"x\",,,,A99)"), "", "TEXTAFTER blank if_not_found");
}

TEST(BuiltinsText3OmittedArgs, TextBeforeBlankReferenceInstanceIsValueError) {
  ExpectErrorResult(EvalWithBlankA99("=TEXTBEFORE(\"xAy\",\"A\",A99,0)"), ErrorCode::Value,
                    "TEXTBEFORE blank reference instance");
}

TEST(BuiltinsText3OmittedArgs, FixedOmittedDecimalsIsTwo) {
  ExpectTextResult(EvalSource("=FIXED(1.234,)"), "1.23", "FIXED omitted decimals");
  ExpectTextResult(EvalWithBlankA99("=FIXED(1234.567,,)"), "1,234.57", "FIXED omitted decimals and no_commas");
  ExpectTextResult(EvalWithBlankA99("=FIXED(1234.567,1,)"), "1,234.6", "FIXED omitted no_commas");
}

TEST(BuiltinsText3OmittedArgs, DollarOmittedDecimalsIsZero) {
  ExpectTextResult(EvalSource("=USDOLLAR(1234.567)"), "$1,234.57", "USDOLLAR absent decimals");
  ExpectTextResult(EvalSource("=USDOLLAR(1234.567,)"), "$1,235", "USDOLLAR omitted decimals");
  const Value zero = EvalSource("=DOLLAR(1234.567,0)");
  ASSERT_TRUE(zero.is_text());
  const std::string expected(zero.as_text());
  ExpectTextResult(EvalSource("=DOLLAR(1234.567,)"), expected, "DOLLAR omitted decimals");
}

TEST(BuiltinsText3OmittedArgs, FixedBlankReferenceDecimalsIsZero) {
  ExpectTextResult(EvalWithBlankA99("=FIXED(1.234,A99)"), "1", "FIXED blank reference decimals");
}

TEST(BuiltinsText3OmittedArgs, TextJoinOmittedIgnoreEmptyIsTrue) {
  ExpectTextResult(EvalSource("=TEXTJOIN(\",\",,\"a\",\"\",\"b\")"), "a,b", "TEXTJOIN omitted ignore_empty");
  ExpectTextResult(EvalSource("=TEXTJOIN(\",\",,\"a\",,\"b\")"), "a,b", "TEXTJOIN omitted ignore_empty and text");
  ExpectTextResult(EvalSource("=TEXTJOIN(\",\",,\"a\",\"\",)"), "a", "TEXTJOIN omitted trailing text");
}

TEST(BuiltinsText3OmittedArgs, TextJoinOmittedTextIsEmptyValue) {
  ExpectTextResult(EvalSource("=TEXTJOIN(\",\",FALSE,\"a\",,\"b\")"), "a,,b", "TEXTJOIN FALSE omitted text");
  ExpectTextResult(EvalSource("=TEXTJOIN(\",\",TRUE,\"a\",,\"b\")"), "a,b", "TEXTJOIN TRUE omitted text");
}

TEST(BuiltinsText3OmittedArgs, TextJoinBlankReferenceIgnoreEmptyIsFalse) {
  ExpectTextResult(EvalWithBlankA99("=TEXTJOIN(\",\",A99,\"a\",\"\",\"b\")"), "a,,b",
                   "TEXTJOIN blank reference ignore_empty");
}

// ---------------------------------------------------------------------------
// TEXTBEFORE / TEXTAFTER case-insensitive matching folds case per code point.
// ---------------------------------------------------------------------------

TEST(BuiltinsText3TextBeforeFold, FoldsLatinFullwidthAndGreekCase) {
  ExpectTextResult(EvalSource("=TEXTBEFORE(\"xAy\",\"a\",,1)"), "x", "ASCII");
  ExpectTextResult(EvalSource("=TEXTBEFORE(\"x\xC3\x89y\",\"\xC3\xA9\",,1)"), "x", "Latin E acute");
  ExpectTextResult(EvalSource("=TEXTAFTER(\"x\xC3\x89y\",\"\xC3\xA9\",,1)"), "y", "Latin E acute after");
  ExpectTextResult(EvalSource("=TEXTBEFORE(\"x\xEF\xBC\xA1y\",\"\xEF\xBD\x81\",,1)"), "x", "fullwidth A");
  ExpectTextResult(EvalSource("=TEXTBEFORE(\"x\xCE\xA3y\",\"\xCF\x83\",,1)"), "x", "Greek sigma");
}

TEST(BuiltinsText3TextBeforeFold, DoesNotFoldWidthKanaOrSharpS) {
  ExpectErrorResult(EvalSource("=TEXTBEFORE(\"x\xEF\xBC\xA1y\",\"a\",,1)"), ErrorCode::NA, "fullwidth vs ASCII");
  ExpectErrorResult(EvalSource("=TEXTBEFORE(\"x\xE3\x82\xA2y\",\"\xEF\xBD\xB1\",,1)"), ErrorCode::NA,
                    "katakana vs halfwidth");
  ExpectErrorResult(EvalSource("=TEXTBEFORE(\"x\xE3\x82\xA2y\",\"\xE3\x81\x82\",,1)"), ErrorCode::NA,
                    "katakana vs hiragana");
  ExpectErrorResult(EvalSource("=TEXTBEFORE(\"xSSy\",\"\xC3\x9F\",,1)"), ErrorCode::NA, "sharp s vs SS");
}

TEST(BuiltinsText3TextBeforeFold, CaseSensitiveModeKeepsLatinCaseApart) {
  ExpectErrorResult(EvalSource("=TEXTBEFORE(\"x\xC3\x89y\",\"\xC3\xA9\",,0)"), ErrorCode::NA, "Latin E acute mode 0");
}

TEST(BuiltinsText3TextBeforeFold, InstanceCountsFoldedHitsOverOriginalBytes) {
  ExpectTextResult(EvalSource("=TEXTBEFORE(\"a\xC3\x89"
                              "b\xC3\xA9"
                              "c\",\"\xC3\xA9\",2,1)"),
                   "a\xC3\x89"
                   "b",
                   "second folded hit");
  ExpectTextResult(EvalSource("=TEXTAFTER(\"a\xC3\x89"
                              "b\xC3\xA9"
                              "c\",\"\xC3\xA9\",-2,1)"),
                   "b\xC3\xA9"
                   "c",
                   "second-to-last folded hit");
}

// An array link_location gives the result its shape and friendly_name gives its top-left value; a single
// link_location is applied over every element of friendly_name.
TEST(BuiltinsText3Hyperlink, AnArrayLinkGivesTheShape) {
  struct Row {
    const char* formula;
    std::uint32_t rows;
    std::uint32_t cols;
    double first;
    double second;
  };
  for (const Row& row :
       {Row{"=HYPERLINK({\"u\";\"v\"},{7,8})", 2U, 1U, 7.0, 7.0},
        Row{"=HYPERLINK({\"u\",\"v\"},{7,8})", 1U, 2U, 7.0, 7.0}, Row{"=HYPERLINK({\"u\",\"v\"},7)", 1U, 2U, 7.0, 7.0},
        Row{"=HYPERLINK(\"u\",{7,8})", 1U, 2U, 7.0, 8.0}}) {
    const Value v = EvalSource(row.formula);
    ASSERT_TRUE(v.is_array()) << row.formula;
    ASSERT_EQ(v.as_array_rows(), row.rows) << row.formula;
    ASSERT_EQ(v.as_array_cols(), row.cols) << row.formula;
    EXPECT_EQ(v.as_array_cells()[0].as_number(), row.first) << row.formula;
    EXPECT_EQ(v.as_array_cells()[1].as_number(), row.second) << row.formula;
  }
}

}  // namespace
}  // namespace eval
}  // namespace formulon
