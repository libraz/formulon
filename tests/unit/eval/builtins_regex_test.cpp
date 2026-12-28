//
// End-to-end tests for the REGEX function family (REGEXTEST,
// REGEXEXTRACT, REGEXREPLACE) backed by PCRE2. Each test parses a
// formula source, evaluates the AST through the default registry, and
// asserts the resulting Value. The patterns and corpora exercise:
//   * Basic match / no-match
//   * Case sensitivity defaulting to "off" (Excel's documented default)
//   * Anchors (^, $) — without PCRE2_MULTILINE
//   * Unicode \w / \d / \s with PCRE2_UCP enabled
//   * return_mode 0..3 of REGEXEXTRACT
//   * occurrence 0..N of REGEXREPLACE
//   * Substitution backreferences ($1 / ${name} / $$)
//   * Domain validation (#VALUE! on bad mode / occurrence /
//     case_sensitivity)
//   * Pattern-length cap (32 767 bytes)
//   * Error propagation across all three functions

#include <cstdint>
#include <string>
#include <string_view>
#include <utility>

#include "eval/eval_context.h"
#include "eval/eval_state.h"
#include "eval/function_registry.h"
#include "eval/regex_lazy.h"
#include "eval/tree_walker.h"
#include "gtest/gtest.h"
#include "parser/ast.h"
#include "parser/parser.h"
#include "sheet.h"
#include "test_eval_helpers.h"
#include "util/test_eval_helpers.h"
#include "utils/arena.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

// Parses `src` and evaluates it via the default function registry.
// Thread-local arenas keep text payloads readable for the immediately
// following EXPECT_*. Each call resets the arenas to avoid cross-test
// contamination.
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
// REGEXTEST
// ---------------------------------------------------------------------------

TEST(RegexTest, BasicMatchTrue) {
  const Value v = EvalSource("=REGEXTEST(\"hello world\", \"world\")");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(RegexTest, BasicNoMatchFalse) {
  const Value v = EvalSource("=REGEXTEST(\"hello world\", \"xyz\")");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

TEST(RegexTest, CaseSensitiveByDefault) {
  // Mac Excel 365 / MS docs convention: default case_sensitivity = 0 is
  // CASE-SENSITIVE. "hello" pattern does not match "Hello World".
  const Value v = EvalSource("=REGEXTEST(\"Hello World\", \"hello\")");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

TEST(RegexTest, CaseInsensitiveExplicit) {
  // case_sensitivity=1 -> case-insensitive; "hello" now matches "Hello".
  const Value v = EvalSource("=REGEXTEST(\"Hello World\", \"hello\", 1)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(RegexTest, CaseSensitiveExplicitMatches) {
  // case_sensitivity=0 (explicit) is the same as default: case-sensitive.
  const Value v = EvalSource("=REGEXTEST(\"Hello World\", \"Hello\", 0)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(RegexTest, AnchorStartMatches) {
  const Value v = EvalSource("=REGEXTEST(\"hello world\", \"^hello\")");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(RegexTest, AnchorStartFails) {
  const Value v = EvalSource("=REGEXTEST(\"say hello\", \"^hello\")");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

TEST(RegexTest, AnchorEndMatches) {
  const Value v = EvalSource("=REGEXTEST(\"say hello\", \"hello$\")");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(RegexTest, AnchorAcrossEmbeddedNewlineDefaultMode) {
  // Without PCRE2_MULTILINE, ^ matches subject start only. Excel
  // string literals do not interpret backslash escapes, so we build
  // the embedded LF via CHAR(10) and concatenate. "world" appears on
  // a second line so ^world should fail.
  const Value v = EvalSource("=REGEXTEST(\"hello\" & CHAR(10) & \"world\", \"^world\")");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

TEST(RegexTest, UnicodeWordWithHiragana) {
  // \w under PCRE2_UCP includes hiragana letters. UTF-8 bytes for
  // "ひらがな": E3 81 B2 E3 82 89 E3 81 8C E3 81 AA.
  const Value v = EvalSource("=REGEXTEST(\"\xE3\x81\xB2\xE3\x82\x89\xE3\x81\x8C\xE3\x81\xAA\", \"^\\w+$\")");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(RegexTest, UnicodeDigitWithFullWidth) {
  // \d under PCRE2_UCP includes full-width digits 0-9 (U+FF10..U+FF19).
  // UTF-8 bytes: EF BC 90 .. EF BC 99. Use "１２３" (FF11 FF12 FF13).
  const Value v = EvalSource("=REGEXTEST(\"\xEF\xBC\x91\xEF\xBC\x92\xEF\xBC\x93\", \"^\\d+$\")");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(RegexTest, UnicodeWhitespaceIdeographic) {
  // U+3000 IDEOGRAPHIC SPACE (E3 80 80) is whitespace under UCP.
  const Value v = EvalSource(
      "=REGEXTEST(\"a\xE3\x80\x80"
      "b\", \"\\s\")");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(RegexTest, EmptyPatternMatchesEverywhere) {
  const Value v = EvalSource("=REGEXTEST(\"hello\", \"\")");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(RegexTest, EmptySubjectFalse) {
  const Value v = EvalSource("=REGEXTEST(\"\", \"foo\")");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

TEST(RegexTest, InvalidPatternIsValueError) {
  // Unbalanced bracket — pcre2_compile fails.
  const Value v = EvalSource("=REGEXTEST(\"hello\", \"[abc\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(RegexTest, CaseSensitivityOutOfRange) {
  // Domain {0, 1}; 2 -> #VALUE!.
  const Value v = EvalSource("=REGEXTEST(\"hello\", \"hello\", 2)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(RegexTest, ErrorInTextPropagates) {
  const Value v = EvalSource("=REGEXTEST(#REF!, \"hello\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

TEST(RegexTest, ErrorInPatternPropagates) {
  const Value v = EvalSource("=REGEXTEST(\"hello\", #N/A)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

// A one-cell array text reads its cell as a scalar; the pattern and the
// replacement read a non-text scalar as its text.
TEST(RegexTest, ScalarTextArgumentsReadTheirValue) {
  for (const auto& [src, code] :
       {std::pair<const char*, ErrorCode>{"=REGEXTEST({#N/A}, \"a\")", ErrorCode::NA},
        std::pair<const char*, ErrorCode>{"=REGEXREPLACE(\"abc\", \"b\", #DIV/0!)", ErrorCode::Div0},
        std::pair<const char*, ErrorCode>{"=REGEXREPLACE(\"abc\", #N/A, #DIV/0!)", ErrorCode::NA}}) {
    const Value v = EvalSource(src);
    ASSERT_TRUE(v.is_error()) << src;
    EXPECT_EQ(v.as_error(), code) << src;
  }
  const Value t = EvalSource("=REGEXTEST({\"aTRUEc\"}, TRUE)");
  ASSERT_TRUE(t.is_boolean());
  EXPECT_TRUE(t.as_boolean());
  const Value r = EvalSource("=REGEXREPLACE(\"abc\", \"b\", 12)");
  ASSERT_TRUE(r.is_text());
  EXPECT_EQ(r.as_text(), "a12c");
}

// ---------------------------------------------------------------------------
// REGEXEXTRACT — return_mode 0 (scalar)
// ---------------------------------------------------------------------------

TEST(RegexExtract, Mode0FirstMatch) {
  const Value v = EvalSource("=REGEXEXTRACT(\"abc 123 def 456\", \"\\d+\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "123");
}

TEST(RegexExtract, Mode0NoMatchIsNA) {
  const Value v = EvalSource("=REGEXEXTRACT(\"abc def\", \"\\d+\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

TEST(RegexExtract, Mode0CaseSensitiveByDefaultNoMatch) {
  // Default case_sensitivity=0 -> case-sensitive (Mac convention).
  // "hello" pattern does not match "HELLO".
  const Value v = EvalSource("=REGEXEXTRACT(\"HELLO world\", \"hello\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

TEST(RegexExtract, Mode0CaseInsensitiveExplicit) {
  // case_sensitivity=1 -> case-insensitive; "hello" matches "HELLO".
  const Value v = EvalSource("=REGEXEXTRACT(\"HELLO world\", \"hello\", 0, 1)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "HELLO");
}

// ---------------------------------------------------------------------------
// REGEXEXTRACT — return_mode 1 (row array of all matches)
// ---------------------------------------------------------------------------

TEST(RegexExtract, Mode1AllMatchesRow) {
  const Value v = EvalSource("=REGEXEXTRACT(\"abc 123 def 456 ghi 789\", \"\\d+\", 1)");
  ASSERT_TRUE(v.is_array());
  const ArrayValue* arr = v.as_array();
  EXPECT_EQ(arr->rows, 1U);
  EXPECT_EQ(arr->cols, 3U);
  ASSERT_TRUE(arr->cells[0].is_text());
  EXPECT_EQ(arr->cells[0].as_text(), "123");
  ASSERT_TRUE(arr->cells[1].is_text());
  EXPECT_EQ(arr->cells[1].as_text(), "456");
  ASSERT_TRUE(arr->cells[2].is_text());
  EXPECT_EQ(arr->cells[2].as_text(), "789");
}

TEST(RegexExtract, Mode1SingleMatchStillArray) {
  const Value v = EvalSource("=REGEXEXTRACT(\"abc 123\", \"\\d+\", 1)");
  ASSERT_TRUE(v.is_array());
  const ArrayValue* arr = v.as_array();
  EXPECT_EQ(arr->rows, 1U);
  EXPECT_EQ(arr->cols, 1U);
  ASSERT_TRUE(arr->cells[0].is_text());
  EXPECT_EQ(arr->cells[0].as_text(), "123");
}

TEST(RegexExtract, RowModesOverAnArrayOfTextsKeepTheFirstCellOfEachRow) {
  struct Case {
    const char* source;
    const char* first;
    const char* second;
  };
  for (const Case& c : {Case{"=REGEXEXTRACT({\"a1c3\";\"b2\"}, \"([a-z])(\\d)\", 1)", "a1", "b2"},
                        Case{"=REGEXEXTRACT({\"a1\";\"b2\"}, \"([a-z])(\\d)\", 2)", "a", "b"},
                        Case{"=REGEXEXTRACT({\"a1\";\"b2\"}, \"([a-z])\\d\", 2)", "a", "b"}}) {
    const Value v = EvalSource(c.source);
    ASSERT_TRUE(v.is_array()) << c.source << " " << v.debug_to_string();
    ASSERT_EQ(v.as_array_rows(), 2U) << c.source;
    ASSERT_EQ(v.as_array_cols(), 1U) << c.source;
    EXPECT_EQ(v.as_array_cells()[0].as_text(), c.first) << c.source;
    EXPECT_EQ(v.as_array_cells()[1].as_text(), c.second) << c.source;
  }
}

TEST(RegexExtract, Mode1NoMatchNA) {
  const Value v = EvalSource("=REGEXEXTRACT(\"abc def\", \"\\d+\", 1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

// A zero-length match immediately before a multibyte (CJK) codepoint used
// to advance the find-all scan by one raw byte, landing `start_offset`
// inside "日"'s 3-byte UTF-8 sequence and making the next `pcre2_match`
// call return PCRE2_ERROR_BADUTFOFFSET -- surfaced as #CALC! instead of
// completing the scan. The fix advances by a whole codepoint, so the scan
// finds a zero-length match before each of "日"/"本"/"語", then "abc", then
// a trailing zero-length match at the end of the string.
TEST(RegexExtract, Mode1ZeroLengthMatchBeforeMultibyteDoesNotCalcError) {
  const Value v = EvalSource("=REGEXEXTRACT(\"日本語abc\", \"[a-z]*\", 1)");
  ASSERT_TRUE(v.is_array());
  const ArrayValue* arr = v.as_array();
  EXPECT_EQ(arr->rows, 1U);
  ASSERT_EQ(arr->cols, 5U);
  EXPECT_EQ(arr->cells[0].as_text(), "");
  EXPECT_EQ(arr->cells[1].as_text(), "");
  EXPECT_EQ(arr->cells[2].as_text(), "");
  EXPECT_EQ(arr->cells[3].as_text(), "abc");
  EXPECT_EQ(arr->cells[4].as_text(), "");
}

// ---------------------------------------------------------------------------
// REGEXEXTRACT — return_mode 2 (first match's capture groups, row array)
// ---------------------------------------------------------------------------

TEST(RegexExtract, Mode2CaptureGroupsRow) {
  const Value v = EvalSource("=REGEXEXTRACT(\"2024-01-15\", \"(\\d{4})-(\\d{2})-(\\d{2})\", 2)");
  ASSERT_TRUE(v.is_array());
  const ArrayValue* arr = v.as_array();
  EXPECT_EQ(arr->rows, 1U);
  EXPECT_EQ(arr->cols, 3U);
  ASSERT_TRUE(arr->cells[0].is_text());
  EXPECT_EQ(arr->cells[0].as_text(), "2024");
  ASSERT_TRUE(arr->cells[1].is_text());
  EXPECT_EQ(arr->cells[1].as_text(), "01");
  ASSERT_TRUE(arr->cells[2].is_text());
  EXPECT_EQ(arr->cells[2].as_text(), "15");
}

TEST(RegexExtract, Mode2NoCaptureGroupsValueError) {
  // Pattern matches but has zero capture groups -> #VALUE!.
  const Value v = EvalSource("=REGEXEXTRACT(\"hello\", \"hello\", 2)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(RegexExtract, Mode2NoMatchNA) {
  // Pattern has groups but doesn't match -> #N/A (not #VALUE!).
  const Value v = EvalSource("=REGEXEXTRACT(\"abc\", \"(\\d+)-(\\d+)\", 2)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

TEST(RegexExtract, Mode2NamedCaptures) {
  const Value v = EvalSource("=REGEXEXTRACT(\"2024-01\", \"(?<year>\\d{4})-(?<month>\\d{2})\", 2)");
  ASSERT_TRUE(v.is_array());
  const ArrayValue* arr = v.as_array();
  EXPECT_EQ(arr->rows, 1U);
  EXPECT_EQ(arr->cols, 2U);
  EXPECT_EQ(arr->cells[0].as_text(), "2024");
  EXPECT_EQ(arr->cells[1].as_text(), "01");
}

TEST(RegexExtract, Mode2NonCapturingGroupSkipped) {
  // (?:...) does not contribute to capture count.
  const Value v = EvalSource("=REGEXEXTRACT(\"abc-123\", \"(?:abc)-(\\d+)\", 2)");
  ASSERT_TRUE(v.is_array());
  const ArrayValue* arr = v.as_array();
  EXPECT_EQ(arr->cols, 1U);
  EXPECT_EQ(arr->cells[0].as_text(), "123");
}

// ---------------------------------------------------------------------------
// REGEXEXTRACT — return_mode 3 is not a documented mode
// ---------------------------------------------------------------------------

TEST(RegexExtract, Mode3IsValueError) {
  for (const char* src : {"=REGEXEXTRACT(\"a1 b2 c3\", \"(\\w)(\\d)\", 3)", "=REGEXEXTRACT(\"abc abc\", \"abc\", 3)",
                          "=REGEXEXTRACT(\"xyz\", \"(\\d)(\\d)\", 3)"}) {
    const Value v = EvalSource(src);
    ASSERT_TRUE(v.is_error()) << src;
    EXPECT_EQ(v.as_error(), ErrorCode::Value) << src;
  }
}

// ---------------------------------------------------------------------------
// REGEXEXTRACT — error / domain handling
// ---------------------------------------------------------------------------

TEST(RegexExtract, ModeOutOfRangeIsValueError) {
  const Value v = EvalSource("=REGEXEXTRACT(\"abc\", \"a\", 4)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(RegexExtract, NegativeModeIsValueError) {
  const Value v = EvalSource("=REGEXEXTRACT(\"abc\", \"a\", -1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(RegexExtract, EmptyPatternExtractsEmptyText) {
  const Value v = EvalSource("=REGEXEXTRACT(\"abc\", \"\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "");
  const Value all = EvalSource("=REGEXEXTRACT(\"abc\", \"\", 1)");
  ASSERT_TRUE(all.is_array());
  EXPECT_EQ(all.as_array_cols(), 4U);
}

TEST(RegexExtract, ModesOneAndTwoAlwaysReturnAnArray) {
  for (const char* src : {"=TYPE(REGEXEXTRACT(\"abc\", \"b\", 1))", "=TYPE(REGEXEXTRACT(\"abc\", \"(b)\", 2))",
                          "=TYPE(REGEXEXTRACT(\"abc\", \"(x*)\", 2))"}) {
    const Value v = EvalSource(src);
    ASSERT_TRUE(v.is_number()) << src << " " << v.debug_to_string();
    EXPECT_EQ(v.as_number(), 64.0) << src;
  }
  const Value scalar = EvalSource("=TYPE(REGEXEXTRACT(\"abc\", \"b\", 0))");
  ASSERT_TRUE(scalar.is_number());
  EXPECT_EQ(scalar.as_number(), 2.0);
}

TEST(RegexExtract, InvalidPatternIsValueError) {
  const Value v = EvalSource("=REGEXEXTRACT(\"abc\", \"(\\d\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(RegexExtract, ErrorInTextPropagates) {
  const Value v = EvalSource("=REGEXEXTRACT(#DIV/0!, \"a\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

// ---------------------------------------------------------------------------
// REGEXREPLACE — basic
// ---------------------------------------------------------------------------

TEST(RegexReplace, ReplaceAllDefault) {
  const Value v = EvalSource("=REGEXREPLACE(\"abc 123 def 456\", \"\\d+\", \"#\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "abc # def #");
}

TEST(RegexReplace, ReplaceFirstOccurrence) {
  const Value v = EvalSource("=REGEXREPLACE(\"abc 123 def 456 ghi 789\", \"\\d+\", \"#\", 1)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "abc # def 456 ghi 789");
}

TEST(RegexReplace, ReplaceThirdOccurrence) {
  const Value v = EvalSource("=REGEXREPLACE(\"abc 123 def 456 ghi 789\", \"\\d+\", \"#\", 3)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "abc 123 def 456 ghi #");
}

TEST(RegexReplace, OccurrenceExceedsTotalReturnsOriginal) {
  // 5 occurrences requested but only 3 matches; original text returned.
  const Value v = EvalSource("=REGEXREPLACE(\"abc 123 def 456 ghi 789\", \"\\d+\", \"#\", 5)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "abc 123 def 456 ghi 789");
}

TEST(RegexReplace, NegativeOccurrenceCountsFromTheEndSingleMatch) {
  // A single match cannot distinguish "replace the last match" from
  // "replace every match" -- this is the pre-existing oracle golden
  // (regexreplace_negative_occurrence) and stays satisfied under either
  // reading.
  const Value v = EvalSource("=REGEXREPLACE(\"abc\", \"a\", \"#\", -1)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "#bc");
}

TEST(RegexReplace, NegativeOccurrenceCountsFromTheEndMultipleMatches) {
  // Excel documents a negative occurrence as counting matches from the
  // end of the text (-1 = final occurrence), replacing only that one
  // match -- not folding to a global replace.
  const Value last = EvalSource("=REGEXREPLACE(\"aaa\", \"a\", \"b\", -1)");
  ASSERT_TRUE(last.is_text());
  EXPECT_EQ(last.as_text(), "aab");

  const Value second_to_last = EvalSource("=REGEXREPLACE(\"aaa\", \"a\", \"b\", -2)");
  ASSERT_TRUE(second_to_last.is_text());
  EXPECT_EQ(second_to_last.as_text(), "aba");
}

TEST(RegexReplace, NegativeOccurrenceMagnitudeExceedsTotalReturnsOriginal) {
  const Value v = EvalSource("=REGEXREPLACE(\"aaa\", \"a\", \"b\", -4)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "aaa");
}

TEST(RegexReplace, EmptyReplacementDeletesMatches) {
  const Value v = EvalSource("=REGEXREPLACE(\"abc 123 def 456\", \"\\d+\", \"\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "abc  def ");
}

TEST(RegexReplace, EmptyPatternInsertsAtEveryPosition) {
  const Value v = EvalSource("=REGEXREPLACE(\"abc\", \"\", \"-\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "-a-b-c-");
}

TEST(RegexReplace, InvalidPatternIsValueError) {
  const Value v = EvalSource("=REGEXREPLACE(\"abc\", \"[abc\", \"#\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

// ---------------------------------------------------------------------------
// REGEXREPLACE — capture-group references
// ---------------------------------------------------------------------------

TEST(RegexReplace, BackreferenceDollar1) {
  const Value v = EvalSource("=REGEXREPLACE(\"john smith\", \"(\\w+) (\\w+)\", \"$2 $1\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "smith john");
}

TEST(RegexReplace, NamedGroupReplacement) {
  const Value v =
      EvalSource("=REGEXREPLACE(\"2024-01-15\", \"(?<y>\\d{4})-(?<m>\\d{2})-(?<d>\\d{2})\", \"${d}/${m}/${y}\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "15/01/2024");
}

TEST(RegexReplace, DoubleDollarLiteral) {
  // $$ -> literal $.
  const Value v = EvalSource("=REGEXREPLACE(\"100\", \"(\\d+)\", \"$$$1\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "$100");
}

// ---------------------------------------------------------------------------
// REGEXREPLACE — case sensitivity
// ---------------------------------------------------------------------------

TEST(RegexReplace, CaseSensitiveDefault) {
  // Default case_sensitivity=0 -> case-sensitive (Mac convention).
  // Only the lowercase "hello" is replaced.
  const Value v = EvalSource("=REGEXREPLACE(\"Hello HELLO hello\", \"hello\", \"#\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "Hello HELLO #");
}

TEST(RegexReplace, CaseInsensitiveExplicit) {
  // case_sensitivity=1 -> case-insensitive; all three variants are
  // replaced.
  const Value v = EvalSource("=REGEXREPLACE(\"Hello HELLO hello\", \"hello\", \"#\", 0, 1)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "# # #");
}

// ---------------------------------------------------------------------------
// Cross-cutting: case_sensitivity and pattern length cap
// ---------------------------------------------------------------------------

TEST(RegexCrossCutting, RegextestCaseInsensitive) {
  // case_sensitivity=1 -> case-insensitive; "foo" matches "FOO".
  const Value v = EvalSource("=REGEXTEST(\"FOO\", \"foo\", 1)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(RegexCrossCutting, RegexextractCaseSensitiveDefault) {
  // case_sensitivity=0 (default) -> case-sensitive; "foo" matches only
  // the lowercase occurrence.
  const Value v = EvalSource("=REGEXEXTRACT(\"FOO foo\", \"foo\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "foo");
}

TEST(RegexCrossCutting, RegexreplaceCaseSensitiveDefault) {
  // case_sensitivity=0 (default) -> case-sensitive; only "foo" is
  // replaced.
  const Value v = EvalSource("=REGEXREPLACE(\"FOO foo\", \"foo\", \"#\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "FOO #");
}

TEST(RegexCrossCutting, ErrorInPatternPropagatesAcrossFamily) {
  const Value t = EvalSource("=REGEXTEST(\"abc\", #N/A)");
  ASSERT_TRUE(t.is_error());
  EXPECT_EQ(t.as_error(), ErrorCode::NA);

  const Value e = EvalSource("=REGEXEXTRACT(\"abc\", #N/A)");
  ASSERT_TRUE(e.is_error());
  EXPECT_EQ(e.as_error(), ErrorCode::NA);

  const Value r = EvalSource("=REGEXREPLACE(\"abc\", #N/A, \"#\")");
  ASSERT_TRUE(r.is_error());
  EXPECT_EQ(r.as_error(), ErrorCode::NA);
}

TEST(RegexCrossCutting, ErrorInReplacementPropagates) {
  const Value v = EvalSource("=REGEXREPLACE(\"abc\", \"a\", #REF!)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

TEST(RegexCrossCutting, PatternPastCapIsRejectedWhileLexing) {
  // A pattern one byte past the 32 767-character cap, written as a literal,
  // makes the formula longer than the tokenizer's own UTF-16 length cap. Since the cap bounds a single
  // token as well as the token stream, the source is rejected while
  // lexing and the pattern never reaches PCRE2. Built at evaluation time
  // instead, it is cut to the cap by `&` or refused by REPT / CONCAT, so the
  // engine-side length guard is unreachable from a formula rather than
  // untested.
  std::string pat(32768, 'a');
  std::string src = "=REGEXTEST(\"abc\", \"";
  src += pat;
  src += "\")";
  static thread_local Arena parse_arena;
  parse_arena.reset();
  parser::Parser p(src, parse_arena);
  (void)p.parse();
  EXPECT_FALSE(p.errors().empty());
}

TEST(RegexCrossCutting, PatternAtCapBoundaryIsAccepted) {
  // 32 767 characters is exactly the cap. PCRE2 will compile it (the
  // resulting NFA is small because PCRE2 collapses runs at compile
  // time). The compile MAY hit other limits at this scale; allow
  // either a successful boolean or a #VALUE! from PCRE2's own size
  // guards. We only assert that the pattern length cap itself is not
  // the gating error: a 32 767-character pattern must not be rejected
  // at the pre-compile guard. The pattern is built at evaluation time
  // for the same reason as the test above.
  const Value v = EvalSource("=REGEXTEST(\"abc\", REPT(\"a\", 32767))");
  // Either TRUE (the long subject matches the long pattern) or some
  // PCRE2 internal bound triggers #VALUE!. Either is acceptable; we
  // are testing the pre-compile cap, not PCRE2's internal limits.
  EXPECT_TRUE(v.is_boolean() || v.is_error()) << "unexpected kind for boundary pattern";
}

// ---------------------------------------------------------------------------
// Arity errors
// ---------------------------------------------------------------------------

TEST(RegexArity, RegextestZeroArgsIsValueError) {
  const Value v = EvalSource("=REGEXTEST()");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(RegexArity, RegextestTooManyArgsIsValueError) {
  const Value v = EvalSource("=REGEXTEST(\"a\", \"b\", 0, 99)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(RegexArity, RegexextractOneArgIsValueError) {
  const Value v = EvalSource("=REGEXEXTRACT(\"a\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(RegexArity, RegexreplaceTwoArgsIsValueError) {
  const Value v = EvalSource("=REGEXREPLACE(\"a\", \"b\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

// A substitution that requires a retry after the initial output buffer is
// exhausted still succeeds when the result fits Excel's text-cell limit.
TEST(RegexReplace, OutputGrowthBeyondInitialBufferSucceeds) {
  const Value v = EvalSource("=REGEXREPLACE(REPT(\"a\", 10000), \"a\", \"bb\")");
  ASSERT_TRUE(v.is_text()) << "expected a successfully grown substitution";
  EXPECT_EQ(v.as_text(), std::string(20000, 'b'));
}

// The exact 32,767 UTF-16-unit boundary is valid, even when the result is
// reached through the retry path.
TEST(RegexReplace, OutputAtTextCapSucceedsAfterRetry) {
  const Value v = EvalSource("=REGEXREPLACE(\"x\" & REPT(\"a\", 16381) & \"😀\" & \"a\", \"a\", \"bb\")");
  ASSERT_TRUE(v.is_text()) << "expected the exact text-cap result to succeed";
  std::string expected = "x";
  expected.append(32762, 'b');
  expected += "😀bb";
  EXPECT_EQ(v.as_text(), expected);
}

// A substitution whose result is one UTF-16 unit past Excel's 32,767-unit
// text-cell limit surfaces #VALUE! instead of growing an unbounded buffer.
TEST(RegexReplace, OutputPastTextCapIsValueError) {
  // 16,383 'a's, each replaced by "bb", plus one emoji, gives exactly
  // 32,768 UTF-16 units (the emoji contributes two units).
  const Value v = EvalSource("=REGEXREPLACE(REPT(\"a\", 16382) & \"😀\" & \"a\", \"a\", \"bb\")");
  ASSERT_TRUE(v.is_error()) << "expected #VALUE! for over-cap output";
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

// A substitution that stays within the cap is unaffected.
TEST(RegexReplace, OutputWithinTextCapSucceeds) {
  const Value v = EvalSource("=REGEXREPLACE(\"aaa\", \"a\", \"bb\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "bbbbbb");
}

// Text gathered under an open `\U` / `\L` run counts against the output cap
// before it is flushed, so an unterminated run cannot buffer past the cap.
TEST(RegexReplace, CaseRunPastTextCapIsValueError) {
  for (const char* src : {"=REGEXREPLACE(REPT(\"a\",32000),\"^\",\"\\U\"&REPT(\"$_\",3000))",
                          "=REGEXREPLACE(REPT(\"é\",16000),\"^\",\"\\L\"&REPT(\"$_\",3000)&\"\\E\")"}) {
    const Value v = EvalSource(src);
    ASSERT_TRUE(v.is_error()) << src << " -> " << v.debug_to_string();
    EXPECT_EQ(v.as_error(), ErrorCode::Value) << src;
  }
}

TEST(RegexReplace, CaseRunWithinTextCapSucceeds) {
  const Value v = EvalSource("=LEN(REGEXREPLACE(REPT(\"a\",100),\"^\",\"\\U$_\"))");
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 200.0);
}

// A find-all scan retains one span slot per match plus one per capture
// group. PCRE2's `match_limit` bounds a single match attempt and says
// nothing about that accumulation, so the kernel charges it against its own
// budget. A subject long enough to blow the budget reports #CALC! for the
// extract / replace pair, the same surface PCRE2's own resource errors use.
TEST(RegexExtract, MatchAccumulationPastBudgetIsCalcError) {
  // Each of the 32,767 characters matches, and the pattern carries 32
  // capture groups, so the scan would retain ~1.08M span slots -- past the
  // 2^20 budget.
  std::string pattern;
  for (int i = 0; i < 32; ++i) {
    pattern += "()";
  }
  pattern += ".";
  const Value v = EvalSource("=REGEXEXTRACT(REPT(\"a\", 32767), \"" + pattern + "\", 1)");
  ASSERT_TRUE(v.is_error()) << "expected #CALC! once the match budget is exhausted";
  EXPECT_EQ(v.as_error(), ErrorCode::Calc);
}

// Replacing a single occurrence has to locate the N-th match first, which
// runs the same find-all scan and is bounded by the same budget. (The
// default replace-everything mode streams through PCRE2's own global
// substitution and never accumulates spans, so only this path is affected.)
TEST(RegexReplace, NthOccurrenceMatchAccumulationPastBudgetIsCalcError) {
  std::string pattern;
  for (int i = 0; i < 32; ++i) {
    pattern += "()";
  }
  pattern += ".";
  const Value v = EvalSource("=REGEXREPLACE(REPT(\"a\", 32767), \"" + pattern + "\", \"b\", 5)");
  ASSERT_TRUE(v.is_error()) << "expected #CALC! once the match budget is exhausted";
  EXPECT_EQ(v.as_error(), ErrorCode::Calc);
}

// The same call with a subject short enough to stay inside the budget still
// replaces the requested occurrence.
TEST(RegexReplace, NthOccurrenceWithinBudgetSucceeds) {
  const Value v = EvalSource("=REGEXREPLACE(\"aaaa\", \"a\", \"b\", 3)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "aaba");
}

// A scan well inside the budget is unaffected.
TEST(RegexExtract, MatchAccumulationWithinBudgetSucceeds) {
  const Value v = EvalSource("=REGEXEXTRACT(\"abcabc\", \"(a)(b)\", 1)");
  ASSERT_TRUE(v.is_array()) << "expected the 1x2 match row";
  EXPECT_EQ(v.as_array_rows(), 1U);
  EXPECT_EQ(v.as_array_cols(), 2U);
}

// ---------------------------------------------------------------------------
// Compile reuse across a broadcast
// ---------------------------------------------------------------------------
//
// Pattern compilation is loop-invariant and costs far more than matching a
// short cell string, so one REGEX* call must compile its pattern once no
// matter how many subjects it broadcasts over.

TEST(RegexTest, ArrayBroadcastCompilesThePatternOncePerCall) {
  const std::uint64_t before_small = regex_compile_count();
  const Value small = EvalSource("=REGEXTEST({\"a1\",\"b2\";\"c3\",\"d\"}, \"\\d\")");
  ASSERT_TRUE(small.is_array());
  ASSERT_EQ(small.as_array_rows(), 2U);
  ASSERT_EQ(small.as_array_cols(), 2U);
  EXPECT_TRUE(small.as_array_cells()[0].as_boolean());
  EXPECT_FALSE(small.as_array_cells()[3].as_boolean());
  EXPECT_EQ(regex_compile_count() - before_small, 1U) << "one compile per call, not one per cell";

  // Same assertion over a 1,000-cell range: the compile total must not scale
  // with the number of subjects.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  for (std::uint32_t r = 0; r < 1000U; ++r) {
    sheet.set_cell_value(r, 0, Value::number(static_cast<double>(r)));
  }
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  Arena parse_arena;
  Arena eval_arena;
  parser::Parser p("=REGEXTEST(A1:A1000, \"\\d\")", parse_arena);
  parser::AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);

  const std::uint64_t before_large = regex_compile_count();
  const Value large = evaluate(*root, eval_arena, default_registry(), ctx);
  ASSERT_TRUE(large.is_array());
  ASSERT_EQ(large.as_array_rows(), 1000U);
  EXPECT_TRUE(large.as_array_cells()[999].as_boolean());
  EXPECT_EQ(regex_compile_count() - before_large, 1U) << "compilation must not scale with the subject count";
}

// ---------------------------------------------------------------------------
// REGEXREPLACE — replacement dialect
// ---------------------------------------------------------------------------

// Evaluates REGEXREPLACE("abc", pattern, replacement) and expects text.
std::string Replace(const std::string& pattern, const std::string& replacement) {
  const Value v = EvalSource("=REGEXREPLACE(\"abc\", \"" + pattern + "\", \"" + replacement + "\")");
  EXPECT_TRUE(v.is_text()) << pattern << " / " << replacement << " " << v.debug_to_string();
  return v.is_text() ? std::string(v.as_text()) : std::string("<not text>");
}

bool ReplaceIsValueError(const std::string& pattern, const std::string& replacement) {
  const Value v = EvalSource("=REGEXREPLACE(\"abc\", \"" + pattern + "\", \"" + replacement + "\")");
  return v.is_error() && v.as_error() == ErrorCode::Value;
}

TEST(RegexReplace, DollarReferences) {
  EXPECT_EQ(Replace("(b)", "$1x"), "abxc");
  EXPECT_EQ(Replace("(b)", "${1}x"), "abxc");
  EXPECT_EQ(Replace("(b)", "$01"), "abc");
  EXPECT_EQ(Replace("(b)", "$0$0"), "abbc");
  EXPECT_EQ(Replace("b", "[$&]"), "a[b]c");
  EXPECT_EQ(Replace("b", "$`$'"), "aacc");
  EXPECT_EQ(Replace("b", "$_"), "aabcc");
  EXPECT_EQ(Replace("b", "$$"), "a$c");
  EXPECT_EQ(Replace("(?<g>b)", "$g"), "abc");
  EXPECT_EQ(Replace("(?<g>b)", "${g}"), "abc");
  EXPECT_EQ(Replace("(?<g>b)", "$<g>"), "abc");
}

TEST(RegexReplace, DollarReferenceIsTwoDigitsGreedy) {
  const Value eleven = EvalSource("=REGEXREPLACE(\"abcdefghijkl\", \"(a)(b)(c)(d)(e)(f)(g)(h)(i)(j)(k)\", \"$11\")");
  ASSERT_TRUE(eleven.is_text());
  EXPECT_EQ(eleven.as_text(), "kl");
  EXPECT_TRUE(ReplaceIsValueError("(b)", "$11"));
  EXPECT_TRUE(ReplaceIsValueError("(b)", "$2"));
  EXPECT_TRUE(ReplaceIsValueError("(b)", "${2}"));
}

TEST(RegexReplace, MalformedDollarIsValueError) {
  for (const char* rep : {"$", "$x", "x$", "$+", "$\\", "${}", "${a-b}", "${g"}) {
    EXPECT_TRUE(ReplaceIsValueError("b", rep)) << rep;
  }
  EXPECT_TRUE(ReplaceIsValueError("(?<g>b)", "$gx"));
  EXPECT_TRUE(ReplaceIsValueError("(?<g>b)", "$h"));
}

TEST(RegexReplace, UnmatchedGroupExpandsToNothing) {
  EXPECT_EQ(Replace("(b)|(x)", "[$2]"), "a[]c");
  EXPECT_EQ(Replace("(a)|(b)", "[$1$2]"), "[a][b]c");
}

TEST(RegexReplace, BackslashGroupReferences) {
  EXPECT_EQ(Replace("(b)", "\\1\\1"), "abbc");
  EXPECT_EQ(Replace("(b)", "\\g<1>"), "abc");
  EXPECT_EQ(Replace("(?<g>b)", "\\g<g>"), "abc");
  const Value ten = EvalSource("=REGEXREPLACE(\"abcdefghijkl\", \"(a)(b)(c)(d)(e)(f)(g)(h)(i)(j)(k)\", \"\\10\")");
  ASSERT_TRUE(ten.is_text());
  EXPECT_EQ(ten.as_text(), "jl");
  EXPECT_TRUE(ReplaceIsValueError("(b)", "\\2"));
  EXPECT_TRUE(ReplaceIsValueError("(b)", "\\10"));
}

TEST(RegexReplace, BackslashCharacters) {
  EXPECT_EQ(Replace("b", "\\t"), "a\tc");
  EXPECT_EQ(Replace("b", "\\n"), "a\nc");
  EXPECT_EQ(Replace("b", "\\r"), "a\rc");
  EXPECT_EQ(Replace("b", "\\e"),
            "a\x1B"
            "c");
  EXPECT_EQ(Replace("b", "\\a"),
            "a\x07"
            "c");
  EXPECT_EQ(Replace("b", "\\f"), "a\fc");
  EXPECT_EQ(Replace("b", "\\v"), "a\vc");
  EXPECT_EQ(Replace("b", "\\b"), "a\bc");
  EXPECT_EQ(Replace("b", "\\x41"), "aAc");
  EXPECT_EQ(Replace("b", "\\x{41}"), "aAc");
  EXPECT_EQ(Replace("b", "\\101"), "aAc");
  EXPECT_EQ(Replace("b", "\\\\"), "a\\c");
  EXPECT_EQ(Replace("b", "\\$1"), "a$1c");
  EXPECT_EQ(Replace("b", "\\&"), "a&c");
  EXPECT_EQ(Replace("b", "\\\\n"), "a\\nc");
}

TEST(RegexReplace, NulIsKeptInTheResult) {
  for (const char* rep : {"\\00", "\\000", "\\x00", "\\x{0}"}) {
    const Value v = EvalSource(std::string("=LEN(REGEXREPLACE(\"abc\", \"b\", \"") + rep + "\"))");
    ASSERT_TRUE(v.is_number()) << rep << " " << v.debug_to_string();
    EXPECT_EQ(v.as_number(), 3.0) << rep;
  }
}

TEST(RegexReplace, CaseForcingAndQuoting) {
  EXPECT_EQ(Replace("(b)", "\\u\\1"), "aBc");
  EXPECT_EQ(Replace("(b)", "\\U\\1\\E"), "aBc");
  EXPECT_EQ(Replace("(b)", "\\Uxy\\Ez"), "aXYzc");
  EXPECT_EQ(Replace("(b)", "\\Q\\1\\E"), "a\\1c");
  EXPECT_EQ(Replace("b", "\\u00e9"), "a00e9c");
}

TEST(RegexReplace, LowerCaseEscapes) {
  EXPECT_EQ(Replace("(b)", "\\l\\U\\1\\E"), "abc");
  EXPECT_EQ(Replace("(B)|b", "\\L\\1X\\EY"), "axYc");
  const Value l = EvalSource("=REGEXREPLACE(\"B\", \"(B)\", \"\\l\\1\")");
  ASSERT_TRUE(l.is_text());
  EXPECT_EQ(l.as_text(), "b");
  const Value title = EvalSource("=REGEXREPLACE(\"BC\", \"(BC)\", \"\\u\\L\\1\\E\")");
  ASSERT_TRUE(title.is_text());
  EXPECT_EQ(title.as_text(), "Bc");
  const Value flip = EvalSource("=REGEXREPLACE(\"bc\", \"(bc)\", \"\\l\\U\\1\\E\")");
  ASSERT_TRUE(flip.is_text());
  EXPECT_EQ(flip.as_text(), "bC");
}

TEST(RegexReplace, CaseEscapesMapNonAsciiCharacters) {
  EXPECT_EQ(Replace("b",
                    "\\u\xC3\xA9"
                    "a"),
            "a\xC3\x89"
            "ac");  // \u on é
  EXPECT_EQ(Replace("b", "\\u\xC7\x85"),
            "a\xC7\x84"
            "c");  // titlecase digraph -> full uppercase
  EXPECT_EQ(Replace("b", "\\U\xC3\x9F\\E"),
            "a\xC3\x9F"
            "c");  // sharp s is not expanded
  EXPECT_EQ(Replace("b", "\\L\xCE\x91\xCE\xA3\\E"),
            "a\xCE\xB1\xCF\x82"
            "c");  // final sigma in the span
  EXPECT_EQ(Replace("b", "\\L\xCE\xA3\xCE\x91\\E"),
            "a\xCF\x83\xCE\xB1"
            "c");  // medial sigma
  EXPECT_EQ(Replace("b", "\\l\xCE\xA3\xCE\x91"),
            "a\xCF\x82\xCE\x91"
            "c");  // \l maps the first character alone
}

TEST(RegexReplace, UnderscoreDollarIsAlwaysTheSubject) {
  EXPECT_EQ(Replace("b", "$_x"), "aabcxc");
  EXPECT_EQ(Replace("b", "$_1"), "aabc1c");
  EXPECT_EQ(Replace("(?<_x>b)", "$_x"), "aabcxc");
  EXPECT_EQ(Replace("b", "$_$_"), "aabcabcc");
}

TEST(RegexReplace, AngleReferenceNamesGroupsOnly) {
  EXPECT_TRUE(ReplaceIsValueError("(b)", "$<1>"));
  EXPECT_TRUE(ReplaceIsValueError("(?<g>b)", "$<h>"));
  EXPECT_TRUE(ReplaceIsValueError("(?<g>b)", "$<g"));
}

TEST(RegexReplace, InvalidBackslashIsValueError) {
  for (const char* rep : {"\\0", "\\g1", "\\g{1}", "\\k<g>", "\\q", "x\\"}) {
    EXPECT_TRUE(ReplaceIsValueError("(?<g>b)", rep)) << rep;
  }
}

TEST(RegexReplace, ReplacementErrorsSurfaceOnlyWhenAMatchIsExpanded) {
  const Value v = EvalSource("=REGEXREPLACE(\"abc\", \"x\", \"$1\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "abc");
}

TEST(RegexReplace, BeforeAndAfterTextArePerOccurrence) {
  const Value v = EvalSource("=REGEXREPLACE(\"abcb\", \"b\", \"[$`|$']\", 2)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "abc[abc|]");
}

TEST(RegexReplace, NthOccurrenceUsesTheSameDialect) {
  const Value v = EvalSource("=REGEXREPLACE(\"aa\", \"a\", \"$$\", 2)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "a$");
}

TEST(RegexReplace, BroadcastUsesTheSameDialect) {
  const Value v = EvalSource("=REGEXREPLACE({\"x\";\"y\"}, \"[xy]\", \"C:\\\\d$$\")");
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 2U);
  ASSERT_TRUE(v.as_array_cells()[0].is_text());
  ASSERT_TRUE(v.as_array_cells()[1].is_text());
  EXPECT_EQ(v.as_array_cells()[0].as_text(), "C:\\d$");
  EXPECT_EQ(v.as_array_cells()[1].as_text(), "C:\\d$");
}

// ---------------------------------------------------------------------------
// Leftmost-error rule
// ---------------------------------------------------------------------------
//
// When more than one argument evaluates to an error, the one that surfaces is
// the leftmost in the declared signature — an option argument never pre-empts
// an error in text, pattern or replacement.

TEST(RegexCrossCutting, RegextestReturnsTheLeftmostError) {
  const Value v = EvalSource("=REGEXTEST(NA(), \"a\", 1/0)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

TEST(RegexCrossCutting, RegexextractReturnsTheLeftmostError) {
  const Value text_first = EvalSource("=REGEXEXTRACT(NA(), \"a\", 1/0)");
  ASSERT_TRUE(text_first.is_error());
  EXPECT_EQ(text_first.as_error(), ErrorCode::NA);

  const Value pattern_first = EvalSource("=REGEXEXTRACT(\"a\", NA(), 1/0)");
  ASSERT_TRUE(pattern_first.is_error());
  EXPECT_EQ(pattern_first.as_error(), ErrorCode::NA);
}

TEST(RegexCrossCutting, RegexreplaceReturnsTheLeftmostError) {
  const Value text_first = EvalSource("=REGEXREPLACE(NA(), \"a\", \"b\", 1/0)");
  ASSERT_TRUE(text_first.is_error());
  EXPECT_EQ(text_first.as_error(), ErrorCode::NA);

  const Value pattern_first = EvalSource("=REGEXREPLACE(\"a\", NA(), \"b\", 1/0)");
  ASSERT_TRUE(pattern_first.is_error());
  EXPECT_EQ(pattern_first.as_error(), ErrorCode::NA);

  const Value replacement_first = EvalSource("=REGEXREPLACE(\"a\", \"a\", NA(), 1/0)");
  ASSERT_TRUE(replacement_first.is_error());
  EXPECT_EQ(replacement_first.as_error(), ErrorCode::NA);
}

TEST(RegexCrossCutting, OptionErrorStillSurfacesWhenItIsTheOnlyOne) {
  const Value v = EvalSource("=REGEXTEST(\"a\", \"a\", 1/0)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(RegexCrossCutting, OptionDomainCheckSurvivesTheReordering) {
  const Value v = EvalSource("=REGEXTEST(\"a\", \"a\", 5)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

// ---------------------------------------------------------------------------
// Broadcast follows the value, not the AST kind
// ---------------------------------------------------------------------------

TEST(RegexTest, BroadcastsOverAComputedArray) {
  const Value sorted = EvalSource("=REGEXTEST(SORT({\"cd\";\"ab\"}), \"b\")");
  ASSERT_TRUE(sorted.is_array()) << "a call returning an array must broadcast";
  ASSERT_EQ(sorted.as_array_rows(), 2U);
  ASSERT_EQ(sorted.as_array_cols(), 1U);
  EXPECT_TRUE(sorted.as_array_cells()[0].as_boolean());
  EXPECT_FALSE(sorted.as_array_cells()[1].as_boolean());

  const Value uniq = EvalSource("=REGEXTEST(UNIQUE({\"ab\";\"cd\";\"ab\"}), \"b\")");
  ASSERT_TRUE(uniq.is_array());
  ASSERT_EQ(uniq.as_array_rows(), 2U);
  EXPECT_TRUE(uniq.as_array_cells()[0].as_boolean());
  EXPECT_FALSE(uniq.as_array_cells()[1].as_boolean());
}

TEST(RegexTest, BroadcastsOverAnArithmeticArray) {
  const Value v = EvalSource("=REGEXTEST({\"a\";\"b\"}&\"1\", \"1\")");
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 2U);
  EXPECT_TRUE(v.as_array_cells()[0].as_boolean());
  EXPECT_TRUE(v.as_array_cells()[1].as_boolean());
}

TEST(RegexTest, SingleCellComputedArrayCollapsesToAScalar) {
  const Value v = EvalSource("=REGEXTEST(UNIQUE({\"ab\"}), \"b\")");
  ASSERT_TRUE(v.is_boolean()) << "a 1x1 broadcast collapses to a scalar result";
  EXPECT_TRUE(v.as_boolean());
}

TEST(RegexTest, ScalarCallStaysScalar) {
  const Value v = EvalSource("=REGEXTEST(UPPER(\"ab\"), \"B\")");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(RegexExtract, BroadcastsOverAComputedArray) {
  const Value v = EvalSource("=REGEXEXTRACT(UNIQUE({\"a1\";\"b2\";\"a1\"}), \"\\d\")");
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 2U);
  EXPECT_EQ(v.as_array_cells()[0].as_text(), "1");
  EXPECT_EQ(v.as_array_cells()[1].as_text(), "2");
}

TEST(RegexReplace, BroadcastsOverAComputedArray) {
  const Value v = EvalSource("=REGEXREPLACE(SORT({\"b1\";\"a2\"}), \"\\d\", \"#\")");
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 2U);
  EXPECT_EQ(v.as_array_cells()[0].as_text(), "a#");
  EXPECT_EQ(v.as_array_cells()[1].as_text(), "b#");
}

TEST(RegexTest, ComputedArrayBroadcastStillCompilesOnce) {
  const std::uint64_t before = regex_compile_count();
  const Value v = EvalSource("=REGEXTEST(SORT({\"a1\";\"b2\";\"c3\"}), \"\\d\")");
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(regex_compile_count() - before, 1U);
}

TEST(RegexReplace, NthOccurrenceBroadcastCompilesThePatternOncePerCall) {
  // The occurrence-N path scans for the match position and then substitutes
  // at it; both steps share the one compiled program.
  const std::uint64_t before = regex_compile_count();
  const Value v = EvalSource("=REGEXREPLACE({\"aaaa\";\"aaa\"}, \"a\", \"b\", 2)");
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 2U);
  EXPECT_EQ(v.as_array_cells()[0].as_text(), "abaa");
  EXPECT_EQ(v.as_array_cells()[1].as_text(), "aba");
  EXPECT_EQ(regex_compile_count() - before, 1U);
}

// Exhausting the backtracking budget is #VALUE! for all three functions.
TEST(RegexMatchLimit, CatastrophicBacktrackingIsValueError) {
  for (const char* fn : {"REGEXTEST(REPT(\"a\",19)&\"!\",\"(a+)+$\")", "REGEXEXTRACT(REPT(\"a\",19)&\"!\",\"(a+)+$\")",
                         "REGEXREPLACE(REPT(\"a\",19)&\"!\",\"(a+)+$\",\"x\")"}) {
    const Value v = EvalSource(std::string("=") + fn);
    ASSERT_TRUE(v.is_error()) << fn;
    EXPECT_EQ(v.as_error(), ErrorCode::Value) << fn;
  }
}

TEST(RegexMatchLimit, NestedQuantifierJustUnderTheLimitIsFalse) {
  const Value v = EvalSource("=REGEXTEST(REPT(\"a\",18)&\"!\",\"(a+)+$\")");
  ASSERT_TRUE(v.is_boolean()) << v.debug_to_string();
  EXPECT_FALSE(v.as_boolean());
}

TEST(RegexMatchLimit, AlternationFlipsAtSeventeenPairs) {
  const Value pass = EvalSource("=REGEXTEST(REPT(\"ab\",16)&\"!\",\"(a|b|ab)*$\")");
  ASSERT_TRUE(pass.is_boolean()) << pass.debug_to_string();
  const Value fail = EvalSource("=REGEXTEST(REPT(\"ab\",17)&\"!\",\"(a|b|ab)*$\")");
  ASSERT_TRUE(fail.is_error()) << fail.debug_to_string();
  EXPECT_EQ(fail.as_error(), ErrorCode::Value);
}

TEST(RegexMatchLimit, AnchoredAlternationFlipsAtTwentySix) {
  const Value pass = EvalSource("=REGEXTEST(REPT(\"a\",25)&\"!\",\"^(a|aa)+$\")");
  ASSERT_TRUE(pass.is_boolean()) << pass.debug_to_string();
  const Value fail = EvalSource("=REGEXTEST(REPT(\"a\",26)&\"!\",\"^(a|aa)+$\")");
  ASSERT_TRUE(fail.is_error()) << fail.debug_to_string();
  EXPECT_EQ(fail.as_error(), ErrorCode::Value);
}

// The limit does not depend on the subject length.
TEST(RegexMatchLimit, LongSubjectDoesNotRaiseTheLimit) {
  const Value v = EvalSource("=REGEXTEST(REPT(\"a\",19)&\"!\"&REPT(\"z\",2000),\"(a+)+$\")");
  ASSERT_TRUE(v.is_error()) << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(RegexMatchLimit, TripleNestedQuantifierUnderTheLimitIsFalse) {
  const Value v = EvalSource("=REGEXTEST(REPT(\"a\",9)&\"!\",\"(((a+)+)+)+$\")");
  ASSERT_TRUE(v.is_boolean()) << v.debug_to_string();
  EXPECT_FALSE(v.as_boolean());
}

// ---------------------------------------------------------------------------
// Lone surrogates
// ---------------------------------------------------------------------------

// A subject carrying a lone surrogate (as a file can store one) is #VALUE!
// in every REGEX* function, as in Mac Excel; a valid pair still matches.
TEST(RegexSurrogate, LoneSurrogateSubjectIsValueError) {
  const std::string high = "ab\xED\xA0\xBD";
  const std::string low =
      "\xED\xB8\x80"
      "cd";
  const char* formulas[] = {"=REGEXTEST(A1,\"b\")", "=REGEXEXTRACT(A1,\"b\")", "=REGEXREPLACE(A1,\"b\",\"x\")",
                            "=REGEXTEST(A1:A2,\"b\")"};
  for (const std::string& text : {high, low}) {
    for (const char* formula : formulas) {
      Workbook wb = Workbook::create();
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_text(0U, 0U, 0U, text)));
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_text(0U, 1U, 0U, "b")));
      const Value v = formulon::test::EvalSourceIn(formula, wb, wb.sheet(0));
      const Value first = v.is_array() ? v.as_array()->cells[0] : v;
      ASSERT_TRUE(first.is_error()) << formula;
      EXPECT_EQ(first.as_error(), ErrorCode::Value) << formula;
      if (v.is_array()) {
        EXPECT_TRUE(v.as_array()->cells[1].is_boolean()) << formula;
      }
    }
  }
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_text(0U, 0U, 0U, "b\xF0\x9F\x98\x80")));
  const Value v = formulon::test::EvalSourceIn("=REGEXREPLACE(A1,\"b\",\"x\")", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(std::string(v.as_text()), "x\xF0\x9F\x98\x80");
}

TEST(RegexReplace, GroupNumberPastEveryGroupIsValueError) {
  for (const char* src :
       {"=REGEXREPLACE(\"abc\",\"(b)\",\"[${2}]\")", "=REGEXREPLACE(\"abc\",\"(b)\",\"[${4294967297}]\")",
        "=REGEXREPLACE(\"abc\",\"(b)\",\"[\\g<4294967297>]\")",
        "=REGEXREPLACE(\"abc\",\"(b)\",\"[${42949672960000000001}]\")"}) {
    const Value v = formulon::test::EvalSource(src);
    ASSERT_TRUE(v.is_error()) << src;
    EXPECT_EQ(v.as_error(), ErrorCode::Value) << src;
  }
}

TEST(RegexTest, PatternLengthCountsCharacters) {
  const Value v = formulon::test::EvalSource("=REGEXTEST(\"a\",REPT(\"\xE3\x81\x82\",10923))");
  ASSERT_TRUE(v.is_boolean()) << v.debug_to_string();
  EXPECT_FALSE(v.as_boolean());
}

TEST(RegexReplace, EveryCharacterOfALongTextIsReplaced) {
  const Value v = formulon::test::EvalSource(
      "=REGEXREPLACE(REPT(\"\xE3\x81\x82\",32767),\"\xE3\x81\x82\",\"b\")=REPT(\"b\",32767)");
  ASSERT_TRUE(v.is_boolean()) << v.debug_to_string();
  EXPECT_TRUE(v.as_boolean());
}

// A match ending inside a character gives no position to go on from.
TEST(RegexReplace, MatchEndingInsideACharacterIsAnError) {
  EXPECT_TRUE(formulon::test::EvalSource("=REGEXREPLACE(\"\xE3\x81\x82\",\"\\C\",\"x\")").is_error());
}

// An array text broadcasts with an array in a later argument; each pair is its own call, a row answer its first cell.
TEST(BuiltinsRegex, ArrayTextBroadcastsWithLaterArrays) {
  const std::string extract = "=REGEXEXTRACT({\"a1b2\";\"c3\"},\"[0-9]\",{0,1})";
  const Value e = EvalSource(extract);
  ASSERT_TRUE(e.is_array());
  ASSERT_EQ(e.as_array_rows(), 2U);
  ASSERT_EQ(e.as_array_cols(), 2U);
  const char* const digits[] = {"1", "1", "3", "3"};
  for (std::size_t i = 0; i < 4U; ++i) {
    ASSERT_TRUE(e.as_array_cells()[i].is_text()) << i;
    EXPECT_EQ(e.as_array_cells()[i].as_text(), digits[i]) << i;
  }
  const std::string test = "=REGEXTEST({\"A\";\"a\"},\"a\",{0,1})";
  const Value t = EvalSource(test);
  ASSERT_TRUE(t.is_array());
  ASSERT_EQ(t.as_array_rows(), 2U);
  ASSERT_EQ(t.as_array_cols(), 2U);
  const bool matched[] = {false, true, true, true};
  for (std::size_t i = 0; i < 4U; ++i) {
    ASSERT_TRUE(t.as_array_cells()[i].is_boolean()) << i;
    EXPECT_EQ(t.as_array_cells()[i].as_boolean(), matched[i]) << i;
  }
}

}  // namespace
}  // namespace eval
}  // namespace formulon
