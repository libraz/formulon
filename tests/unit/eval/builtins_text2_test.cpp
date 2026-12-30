//
// End-to-end tests for the second batch of text built-ins: TEXTJOIN,
// UNICHAR, UNICODE, CLEAN, PROPER. Each test parses a formula source,
// evaluates the AST through the default registry, and asserts the
// resulting Value.
//
// Note: CHAR / CODE are intentionally NOT covered here - they require an
// Excel ja-JP codepage decision tracked separately.

#include <string>
#include <string_view>
#include <utility>

#include "eval/eval_context.h"
#include "eval/eval_state.h"
#include "eval/function_registry.h"
#include "eval/tree_walker.h"
#include "excel_profile.h"
#include "gtest/gtest.h"
#include "parser/ast.h"
#include "parser/parser.h"
#include "sheet.h"
#include "util/test_eval_helpers.h"
#include "utils/arena.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

using formulon::test::EvalSource;
using formulon::test::EvalSourceIn;

// ---------------------------------------------------------------------------
// TEXTJOIN
// ---------------------------------------------------------------------------

TEST(BuiltinsText2TextJoin, BasicJoinIgnoreEmptyTrue) {
  const Value v = EvalSource("=TEXTJOIN(\",\", TRUE, \"a\", \"b\", \"c\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "a,b,c");
}

TEST(BuiltinsText2TextJoin, IgnoreEmptyTrueSkipsEmptyArgs) {
  // The empty middle argument is skipped, so the result has no double comma.
  const Value v = EvalSource("=TEXTJOIN(\",\", TRUE, \"a\", \"\", \"b\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "a,b");
}

TEST(BuiltinsText2TextJoin, IgnoreEmptyFalseKeepsEmptyArgs) {
  // With ignore_empty=FALSE, the empty argument participates and yields
  // adjacent delimiters.
  const Value v = EvalSource("=TEXTJOIN(\",\", FALSE, \"a\", \"\", \"b\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "a,,b");
}

TEST(BuiltinsText2TextJoin, IgnoreEmptyFalseAllEmpty) {
  // Three empty args + ignore_empty=FALSE -> two delimiters between them.
  const Value v = EvalSource("=TEXTJOIN(\"-\", FALSE, \"\", \"\", \"\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "--");
}

TEST(BuiltinsText2TextJoin, IgnoreEmptyTrueAllEmptyYieldsEmpty) {
  const Value v = EvalSource("=TEXTJOIN(\"-\", TRUE, \"\", \"\", \"\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "");
}

TEST(BuiltinsText2TextJoin, MultiCharDelimiter) {
  const Value v = EvalSource("=TEXTJOIN(\" / \", TRUE, \"x\", \"y\", \"z\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "x / y / z");
}

TEST(BuiltinsText2TextJoin, EmptyDelimiterConcatenates) {
  const Value v = EvalSource("=TEXTJOIN(\"\", TRUE, \"a\", \"b\", \"c\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "abc");
}

TEST(BuiltinsText2TextJoin, NumberArgCoercesToText) {
  // 42 is rendered "42" and joined.
  const Value v = EvalSource("=TEXTJOIN(\":\", TRUE, \"x\", 42, \"y\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "x:42:y");
}

TEST(BuiltinsText2TextJoin, BoolArgCoercesToText) {
  const Value v = EvalSource("=TEXTJOIN(\",\", TRUE, TRUE, FALSE, \"a\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "TRUE,FALSE,a");
}

TEST(BuiltinsText2TextJoin, ErrorInTextArgPropagates) {
  const Value v = EvalSource("=TEXTJOIN(\",\", TRUE, \"a\", #REF!, \"b\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

TEST(BuiltinsText2TextJoin, IgnoreEmptyKeepsItsErrorAndCoercion) {
  for (const auto& [src, code] :
       {std::pair<const char*, ErrorCode>{"=TEXTJOIN(\",\", #N/A, \"a\")", ErrorCode::NA},
        std::pair<const char*, ErrorCode>{"=TEXTJOIN(\",\", \"x\", \"a\")", ErrorCode::Value}}) {
    const Value v = EvalSource(src);
    ASSERT_TRUE(v.is_error()) << src;
    EXPECT_EQ(v.as_error(), code) << src;
  }
  const Value v = EvalSource("=TEXTJOIN(\",\", \"FALSE\", \"a\", \"\", \"b\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "a,,b");
}

TEST(BuiltinsText2TextJoin, ErrorInDelimiterPropagates) {
  const Value v = EvalSource("=TEXTJOIN(#REF!, TRUE, \"a\", \"b\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

TEST(BuiltinsText2TextJoin, IgnoreEmptyAsNumberOneIsTrue) {
  // Numeric 1 coerces to TRUE for ignore_empty.
  const Value v = EvalSource("=TEXTJOIN(\",\", 1, \"a\", \"\", \"b\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "a,b");
}

TEST(BuiltinsText2TextJoin, IgnoreEmptyAsNumberZeroIsFalse) {
  const Value v = EvalSource("=TEXTJOIN(\",\", 0, \"a\", \"\", \"b\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "a,,b");
}

TEST(BuiltinsText2TextJoin, ResultExceedingCapIsCalcError) {
  // Each REPT yields 32,000 ASCII bytes (= 32,000 UTF-16 units). Two of
  // them plus a 1-byte delimiter sums to 64,001 units, well above the
  // 32,767-unit cap.
  const Value v = EvalSource("=TEXTJOIN(\",\", TRUE, REPT(\"a\", 32000), REPT(\"b\", 32000))");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Calc);
}

TEST(BuiltinsText2TextJoin, JustAtCapIsAllowed) {
  // 32,766 bytes + "" + 1-byte delimiter? Actually we want exactly 32,767:
  // first arg 16,383 chars + delim 1 + second arg 16,383 chars = 32,767.
  const Value v = EvalSource("=TEXTJOIN(\",\", TRUE, REPT(\"a\", 16383), REPT(\"b\", 16383))");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text().size(), 32767u);
}

// One unit past the cap is the first input that fails, so the accept /
// reject boundary is pinned from both sides: 32,767 units is text (above),
// 32,768 is `#CALC!`.
TEST(BuiltinsText2TextJoin, OneUnitOverCapIsCalcError) {
  const Value v = EvalSource("=TEXTJOIN(\",\", TRUE, REPT(\"a\", 16383), REPT(\"b\", 16384))");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Calc);
}

// The cap counts UTF-16 units, not bytes. 16,383 supplementary-plane
// codepoints are 32,766 units but 65,532 bytes, so a byte-based cap would
// reject this and a unit-based one accepts it.
TEST(BuiltinsText2TextJoin, SupplementaryPlaneJustAtCapIsAllowed) {
  const Value v = EvalSource("=TEXTJOIN(\"\", TRUE, REPT(\"\xF0\x9F\x99\x82\", 16383), \"a\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text().size(), 65533u);
}

TEST(BuiltinsText2TextJoin, SupplementaryPlaneOneUnitOverCapIsCalcError) {
  const Value v = EvalSource("=TEXTJOIN(\"\", TRUE, REPT(\"\xF0\x9F\x99\x82\", 16383), \"ab\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Calc);
}

// The cap is reached by the accumulated result, not by any single piece, so
// a long run of small pieces has to fail at the same total as one big one.
TEST(BuiltinsText2TextJoin, CapIsReachedAcrossManySmallPieces) {
  const Value at_cap = EvalSource("=TEXTJOIN(\"\", TRUE, REPT(\"a\", 16000), REPT(\"b\", 16000), REPT(\"c\", 767))");
  ASSERT_TRUE(at_cap.is_text());
  EXPECT_EQ(at_cap.as_text().size(), 32767u);

  const Value over_cap = EvalSource("=TEXTJOIN(\"\", TRUE, REPT(\"a\", 16000), REPT(\"b\", 16000), REPT(\"c\", 768))");
  ASSERT_TRUE(over_cap.is_error());
  EXPECT_EQ(over_cap.as_error(), ErrorCode::Calc);
}

// Past the text cap CONCAT is #CALC!, while `&` and CONCATENATE cut the
// result to 32,767 units, dropping a surrogate pair that straddles the cut.
TEST(BuiltinsText2Concat, ConcatPastCapIsCalcError) {
  const Value at_cap = EvalSource("=LEN(CONCAT(REPT(\"a\",32766),\"b\"))");
  ASSERT_TRUE(at_cap.is_number());
  EXPECT_EQ(at_cap.as_number(), 32767.0);
  for (const char* formula : {"=CONCAT(REPT(\"a\",32767),\"b\")", "=CONCAT(REPT(\"a\",32766),\"\xF0\x9F\x99\x82\")"}) {
    const Value v = EvalSource(formula);
    ASSERT_TRUE(v.is_error()) << formula;
    EXPECT_EQ(v.as_error(), ErrorCode::Calc) << formula;
  }
}

// A result longer than a cell holds is an error in the text functions that can lengthen their input.
TEST(BuiltinsText2Cap, LengthenedTextPastTheCapIsAnError) {
  const struct {
    const char* formula;
    ErrorCode expected;
  } cases[] = {{"=ASC(REPT(\"\xE3\x82\xAC\",32767))", ErrorCode::Value},
               {"=TEXT(REPT(\"a\",32767),\"@\\x\")", ErrorCode::Value},
               {"=ADDRESS(1,1,1,TRUE,REPT(\"a\",32767))", ErrorCode::Value},
               {"=VALUETOTEXT(REPT(\"a\",32767),1)", ErrorCode::Calc},
               {"=ARRAYTOTEXT(MAKEARRAY(200,1,LAMBDA(r,c,REPT(\"a\",200))))", ErrorCode::Calc}};
  const Workbook wb = Workbook::create_for_profile(mac_365_ja_jp_profile());
  for (const auto& c : cases) {
    const Value v = EvalSourceIn(c.formula, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_error()) << c.formula;
    EXPECT_EQ(v.as_error(), c.expected) << c.formula;
  }
  const Value at_cap = EvalSource("=LEN(VALUETOTEXT(REPT(\"a\",32765),1))");
  ASSERT_TRUE(at_cap.is_number());
  EXPECT_EQ(at_cap.as_number(), 32767.0);
}

TEST(BuiltinsText2Concat, AmpersandAndConcatenateCutAtCap) {
  for (const char* formula : {"=LEN(REPT(\"a\",32767)&\"b\")", "=LEN(CONCATENATE(REPT(\"a\",32767),\"b\"))",
                              "=LEN(REPT(\"a\",32767)&REPT(\"b\",32767))"}) {
    const Value v = EvalSource(formula);
    ASSERT_TRUE(v.is_number()) << formula;
    EXPECT_EQ(v.as_number(), 32767.0) << formula;
  }
  const Value last = EvalSource("=RIGHT(REPT(\"a\",32767)&\"b\",1)");
  ASSERT_TRUE(last.is_text());
  EXPECT_EQ(last.as_text(), "a");
  const Value split_pair = EvalSource("=LEN(REPT(\"a\",32766)&\"\xF0\x9F\x99\x82\")");
  ASSERT_TRUE(split_pair.is_number());
  EXPECT_EQ(split_pair.as_number(), 32766.0);
}

TEST(BuiltinsText2TextJoin, TooFewArgsIsArityError) {
  // Two args (delimiter, ignore_empty) but no text values - registry rejects
  // because min_arity = 3.
  const Value v = EvalSource("=TEXTJOIN(\",\", TRUE)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsText2TextJoin, ZeroArgsIsArityError) {
  const Value v = EvalSource("=TEXTJOIN()");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsText2TextJoin, BlankArgIsTreatedAsEmpty) {
  // The "" middle arg parses as a Text("") and is skipped under
  // ignore_empty=TRUE just like an empty literal would be.
  const Value v = EvalSource("=TEXTJOIN(\".\", TRUE, \"a\", \"\", \"b\", \"\", \"c\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "a.b.c");
}

TEST(BuiltinsText2TextJoin, MultiByteDelimiterAndArgs) {
  // Japanese delimiter "、" (U+3001, 3 UTF-8 bytes) joining Japanese args.
  const Value v = EvalSource("=TEXTJOIN(\"\xE3\x80\x81\", TRUE, \"\xE3\x81\x82\", \"\xE3\x81\x84\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "\xE3\x81\x82\xE3\x80\x81\xE3\x81\x84");
}

TEST(BuiltinsText2TextJoin, RangeArgument) {
  // TEXTJOIN registers `accepts_ranges = true`, so A1:A3 should flatten to
  // three text values and join as "a,b,c".
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::text("a"));
  wb.sheet(0).set_cell_value(1, 0, Value::text("b"));
  wb.sheet(0).set_cell_value(2, 0, Value::text("c"));
  const Value v = EvalSourceIn("=TEXTJOIN(\",\", TRUE, A1:A3)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "a,b,c");
}

TEST(BuiltinsText2TextJoin, RangeArgumentSkipsBlanksWhenIgnoreEmpty) {
  // A2 is blank: under ignore_empty=TRUE the range flattens as
  // [a, "", c] and the empty projection of Blank is skipped.
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::text("a"));
  // row 1 left blank
  wb.sheet(0).set_cell_value(2, 0, Value::text("c"));
  const Value v = EvalSourceIn("=TEXTJOIN(\",\", TRUE, A1:A3)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "a,c");
}

// The delimiter position must not be flattened into the text-argument
// list by the generic accepts_ranges dispatcher's per-position rule; a
// range/array delimiter applies cyclically over the flattened text pieces
// instead. Excel's documented example: {";",","} over {1,2,3} -> "1;2,3".
TEST(BuiltinsText2TextJoin, ArrayLiteralDelimiterAppliesCyclically) {
  const Value v = EvalSource("=TEXTJOIN({\";\",\",\"}, TRUE, {1,2,3})");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "1;2,3");
}

TEST(BuiltinsText2TextJoin, RangeDelimiterDoesNotShiftLaterArguments) {
  // A range delimiter used to be spliced into the flattened positional
  // arguments, shifting `ignore_empty` and every text argument to the
  // right instead of being consumed as the delimiter.
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 25, Value::text(";"));  // Z1
  wb.sheet(0).set_cell_value(1, 25, Value::text(","));  // Z2
  const Value v = EvalSourceIn("=TEXTJOIN(Z1:Z2, TRUE, 1, 2, 3)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "1;2,3");
}

TEST(BuiltinsText2TextJoin, RangeDelimiterOfBlankCellsIsEmptyString) {
  // An unpopulated range delimiter coerces every cell to "", so the
  // pieces concatenate with no separator -- not a shape error.
  Workbook wb = Workbook::create();
  const Value v = EvalSourceIn("=TEXTJOIN(Z1:Z2, TRUE, 1, 2, 3)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "123");
}

TEST(BuiltinsText2TextJoin, MixedKindRangeCyclesDelimitersAcrossIgnoreEmpty) {
  // Text cells, coerced number / bool cells and a blank all take their turn in
  // the delimiter cycle; ignore_empty decides whether the blank takes one.
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::text("a"));
  wb.sheet(0).set_cell_value(1, 0, Value::number(1.5));
  wb.sheet(0).set_cell_value(2, 0, Value::boolean(true));
  wb.sheet(0).set_cell_value(4, 0, Value::text("b"));
  const Value keep = EvalSourceIn("=TEXTJOIN({\"-\",\"+\"}, FALSE, A1:A5, 2, \"\", \"c\")", wb, wb.sheet(0));
  ASSERT_TRUE(keep.is_text());
  EXPECT_EQ(keep.as_text(), "a-1.5+TRUE-+b-2+-c");
  const Value skip = EvalSourceIn("=TEXTJOIN({\"-\",\"+\"}, TRUE, A1:A5, 2, \"\", \"c\")", wb, wb.sheet(0));
  ASSERT_TRUE(skip.is_text());
  EXPECT_EQ(skip.as_text(), "a-1.5+TRUE-b+2-c");
}

TEST(BuiltinsText2TextJoin, RepeatedArgumentsKeepTheirOwnText) {
  // Every piece keeps its own text when the same cells feed several arguments.
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::text("x"));
  wb.sheet(0).set_cell_value(1, 0, Value::number(7.0));
  const Value v = EvalSourceIn("=TEXTJOIN(\",\", FALSE, A1:A2, A2:A1, {1,\"q\";TRUE,\"\"})", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "x,7,x,7,1,q,TRUE,");
}

// ---------------------------------------------------------------------------
// UNICHAR
// ---------------------------------------------------------------------------

TEST(BuiltinsText2Unichar, AsciiUppercaseA) {
  const Value v = EvalSource("=UNICHAR(65)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "A");
}

TEST(BuiltinsText2Unichar, AsciiLowestPrintable) {
  // U+0020 SPACE.
  const Value v = EvalSource("=UNICHAR(32)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), " ");
}

TEST(BuiltinsText2Unichar, BmpHiraganaA) {
  // U+3042 "あ" -> 3-byte UTF-8.
  const Value v = EvalSource("=UNICHAR(12354)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "\xE3\x81\x82");
}

TEST(BuiltinsText2Unichar, SupplementaryEmoji) {
  // U+1F600 "😀" -> 4-byte UTF-8.
  const Value v = EvalSource("=UNICHAR(128512)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "\xF0\x9F\x98\x80");
}

TEST(BuiltinsText2Unichar, MaxValidCodepoint) {
  // U+10FFFF -> 4-byte UTF-8 0xF4 0x8F 0xBF 0xBF.
  const Value v = EvalSource("=UNICHAR(1114111)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "\xF4\x8F\xBF\xBF");
}

TEST(BuiltinsText2Unichar, ZeroIsValueError) {
  const Value v = EvalSource("=UNICHAR(0)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsText2Unichar, NegativeIsValueError) {
  const Value v = EvalSource("=UNICHAR(-1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsText2Unichar, AboveMaxIsValueError) {
  // 0x110000 is just past the max codepoint.
  const Value v = EvalSource("=UNICHAR(1114112)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsText2Unichar, SurrogateLowEndIsValueError) {
  // 0xD800 - first UTF-16 surrogate half.
  const Value v = EvalSource("=UNICHAR(55296)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsText2Unichar, SurrogateHighEndIsValueError) {
  // 0xDFFF - last UTF-16 surrogate half.
  const Value v = EvalSource("=UNICHAR(57343)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsText2Unichar, NoncharactersOfTheBasicPlaneAreErrors) {
  for (const char* n : {"64976", "65007", "65534", "65535"}) {
    EXPECT_TRUE(EvalSource("=UNICHAR(" + std::string(n) + ")").is_error()) << n;
  }
  for (const char* n : {"64975", "65008", "65533"}) {
    EXPECT_TRUE(EvalSource("=UNICHAR(" + std::string(n) + ")").is_text()) << n;
  }
}

TEST(BuiltinsText2Unichar, FractionalArgTruncates) {
  // 65.9 -> truncate -> 65 -> "A".
  const Value v = EvalSource("=UNICHAR(65.9)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "A");
}

TEST(BuiltinsText2Unichar, BoolArgCoercesToOne) {
  // TRUE -> 1 -> U+0001 (a control character, but still a valid codepoint).
  const Value v = EvalSource("=UNICHAR(TRUE)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), std::string("\x01", 1));
}

TEST(BuiltinsText2Unichar, TextNumberCoerces) {
  const Value v = EvalSource("=UNICHAR(\"66\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "B");
}

TEST(BuiltinsText2Unichar, ErrorPropagates) {
  const Value v = EvalSource("=UNICHAR(#REF!)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

// ---------------------------------------------------------------------------
// UNICODE
// ---------------------------------------------------------------------------

TEST(BuiltinsText2Unicode, AsciiUppercaseA) {
  const Value v = EvalSource("=UNICODE(\"A\")");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 65.0);
}

TEST(BuiltinsText2Unicode, BmpHiraganaA) {
  const Value v = EvalSource("=UNICODE(\"\xE3\x81\x82\")");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 12354.0);
}

TEST(BuiltinsText2Unicode, SupplementaryEmojiReturnsCodepointNotSurrogate) {
  // "😀" U+1F600 = 128512. Not the high surrogate value 0xD83D = 55357.
  const Value v = EvalSource("=UNICODE(\"\xF0\x9F\x98\x80\")");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 128512.0);
}

TEST(BuiltinsText2Unicode, EmptyStringIsValueError) {
  const Value v = EvalSource("=UNICODE(\"\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsText2Unicode, MultiCharOnlyFirstReturned) {
  const Value v = EvalSource("=UNICODE(\"ABC\")");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 65.0);
}

TEST(BuiltinsText2Unicode, MultiCharJapaneseOnlyFirst) {
  // "あい" -> first char "あ" -> 12354.
  const Value v = EvalSource("=UNICODE(\"\xE3\x81\x82\xE3\x81\x84\")");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 12354.0);
}

TEST(BuiltinsText2Unicode, NumericArgCoercedToText) {
  // 123 -> text "123" -> first char '1' -> 49.
  const Value v = EvalSource("=UNICODE(123)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 49.0);
}

TEST(BuiltinsText2Unicode, BoolArgCoercedToText) {
  // TRUE -> text "TRUE" -> first char 'T' -> 84.
  const Value v = EvalSource("=UNICODE(TRUE)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 84.0);
}

TEST(BuiltinsText2Unicode, RoundTripWithUnichar) {
  const Value v = EvalSource("=UNICODE(UNICHAR(42))");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 42.0);
}

TEST(BuiltinsText2Unicode, ErrorPropagates) {
  const Value v = EvalSource("=UNICODE(#REF!)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

// ---------------------------------------------------------------------------
// CLEAN
// ---------------------------------------------------------------------------

TEST(BuiltinsText2Clean, TabRemoved) {
  const Value v = EvalSource("=CLEAN(\"hello\tworld\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "helloworld");
}

TEST(BuiltinsText2Clean, NulRemoved) {
  // Embedded NUL is a real input byte (the parser allows it inside literals
  // here via UNICHAR(1)+UNICHAR(0)+...); we use CONCAT for safety.
  const Value v = EvalSource("=CLEAN(CONCAT(\"a\", UNICHAR(1), \"b\"))");
  ASSERT_TRUE(v.is_text());
  // U+0001 is < 0x20 so it is stripped.
  EXPECT_EQ(v.as_text(), "ab");
}

TEST(BuiltinsText2Clean, BellRemoved) {
  // U+0007 BEL via UNICHAR.
  const Value v = EvalSource("=CLEAN(CONCAT(\"a\", UNICHAR(7), \"b\"))");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "ab");
}

TEST(BuiltinsText2Clean, NewlineAndCRRemoved) {
  // 0x0A LF and 0x0D CR are both controls.
  const Value v = EvalSource("=CLEAN(CONCAT(\"a\", UNICHAR(10), \"b\", UNICHAR(13), \"c\"))");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "abc");
}

TEST(BuiltinsText2Clean, AllControlBytesStripped) {
  // 0x1F is the highest control byte that should be stripped.
  const Value v = EvalSource("=CLEAN(CONCAT(\"x\", UNICHAR(31), \"y\"))");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "xy");
}

TEST(BuiltinsText2Clean, DelPreserved) {
  // 0x7F DEL is NOT in the 0x00-0x1F range and is preserved.
  const Value v = EvalSource("=CLEAN(CONCAT(UNICHAR(127), \"hello\"))");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "\x7Fhello");
}

TEST(BuiltinsText2Clean, SpacePreserved) {
  // 0x20 SPACE is the boundary; preserved.
  const Value v = EvalSource("=CLEAN(\"a b c\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "a b c");
}

TEST(BuiltinsText2Clean, MultiByteUtf8Preserved) {
  // Japanese bytes are all >= 0x80 so they survive cleaning.
  // Input: "あ\x07い" -> "あい".
  const Value v = EvalSource("=CLEAN(CONCAT(\"\xE3\x81\x82\", UNICHAR(7), \"\xE3\x81\x84\"))");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "\xE3\x81\x82\xE3\x81\x84");
}

TEST(BuiltinsText2Clean, EmptyString) {
  const Value v = EvalSource("=CLEAN(\"\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "");
}

TEST(BuiltinsText2Clean, NoControlsUnchanged) {
  const Value v = EvalSource("=CLEAN(\"hello world\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "hello world");
}

TEST(BuiltinsText2Clean, NumericArgCoerces) {
  // Number 123 renders as "123", which contains no controls.
  const Value v = EvalSource("=CLEAN(123)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "123");
}

TEST(BuiltinsText2Clean, ErrorPropagates) {
  const Value v = EvalSource("=CLEAN(#REF!)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

// ---------------------------------------------------------------------------
// PROPER
// ---------------------------------------------------------------------------

TEST(BuiltinsText2Proper, LowercaseToTitle) {
  const Value v = EvalSource("=PROPER(\"hello world\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "Hello World");
}

TEST(BuiltinsText2Proper, UppercaseToTitle) {
  const Value v = EvalSource("=PROPER(\"HELLO WORLD\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "Hello World");
}

TEST(BuiltinsText2Proper, MixedCase) {
  const Value v = EvalSource("=PROPER(\"hELLo wOrLD\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "Hello World");
}

TEST(BuiltinsText2Proper, HyphenIsWordBoundary) {
  const Value v = EvalSource("=PROPER(\"hello-world\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "Hello-World");
}

TEST(BuiltinsText2Proper, DigitsBreakAndCapNextLetter) {
  // "123abc def456ghi" -> "123Abc Def456Ghi". A digit is a non-letter, so
  // the letter that follows starts a new word.
  const Value v = EvalSource("=PROPER(\"123abc def456ghi\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "123Abc Def456Ghi");
}

TEST(BuiltinsText2Proper, EmptyString) {
  const Value v = EvalSource("=PROPER(\"\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "");
}

TEST(BuiltinsText2Proper, SingleLetter) {
  const Value v = EvalSource("=PROPER(\"a\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "A");
}

TEST(BuiltinsText2Proper, AllPunctuation) {
  // No letters - input passes through untouched.
  const Value v = EvalSource("=PROPER(\"!@#$ %^&*\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "!@#$ %^&*");
}

TEST(BuiltinsText2Proper, AsciiAfterJapaneseContinuesWord) {
  // "あbc" - a hiragana letter is a word character, so 'b' does not start a word.
  const Value v = EvalSource("=PROPER(\"\xE3\x81\x82\x62\x63\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(),
            "\xE3\x81\x82"
            "bc");
}

TEST(BuiltinsText2Proper, MultiByteOnlyPassesThrough) {
  // All-Japanese input: every byte is non-letter, so nothing changes.
  const Value v = EvalSource("=PROPER(\"\xE3\x81\x82\xE3\x81\x84\xE3\x81\x86\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "\xE3\x81\x82\xE3\x81\x84\xE3\x81\x86");
}

TEST(BuiltinsText2Proper, ApostropheBoundary) {
  // Apostrophe is a non-letter, so the next letter is title-cased. Excel
  // treats "don't" -> "Don'T". This mirrors the documented behavior.
  const Value v = EvalSource("=PROPER(\"don't\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "Don'T");
}

TEST(BuiltinsText2Proper, NumericArgCoerces) {
  // 12 renders as "12" - no letters, passes through.
  const Value v = EvalSource("=PROPER(12)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "12");
}

TEST(BuiltinsText2Proper, BoolArgCoerces) {
  // TRUE -> text "TRUE" -> "True".
  const Value v = EvalSource("=PROPER(TRUE)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "True");
}

TEST(BuiltinsText2Proper, ErrorPropagates) {
  const Value v = EvalSource("=PROPER(#REF!)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

// ---------------------------------------------------------------------------
// Lone surrogates (as a file can store one), Mac Excel 365 ja-JP, code points
// ---------------------------------------------------------------------------

// Each lone surrogate is one position and LENB unit; LEN, and the start bound
// MID and SEARCH check, skip a high surrogate in the last position, while
// LEFT / RIGHT / MID slice raw positions. UNICODE reads a low one as its unit.
TEST(BuiltinsText2Surrogate, LoneSurrogatePositionRules) {
  const std::string hi = "\xED\xA0\xBD";
  const std::string lo = "\xED\xB8\x80";
  const struct {
    std::string text;
    const char* formula;
    double expected;  // negative: #VALUE!
  } cases[] = {
      {hi, "=LEN(A1)", 0.0},
      {lo, "=LEN(A1)", 1.0},
      {hi + "a", "=LEN(A1)", 2.0},
      {"a" + hi, "=LEN(A1)", 1.0},
      {hi + hi, "=LEN(A1)", 1.0},
      {lo + hi, "=LEN(A1)", 1.0},
      {"a" + hi + "b", "=LEN(A1)", 3.0},
      {hi, "=LEN(A1&\"z\")", 2.0},
      {hi + "a", "=LEN(LEFT(A1,1))", 0.0},
      {"a" + hi + "b", "=LEN(LEFT(A1,2))", 1.0},
      {"a" + hi, "=LEN(RIGHT(A1,1))", 0.0},
      {hi + "a", "=LEN(RIGHT(A1,1))", 1.0},
      {hi + "a", "=LEN(MID(A1,2,1))", 1.0},
      {hi, "=SEARCH(\"?\",A1)", -1.0},
      {lo, "=SEARCH(\"?\",A1)", 1.0},
      {hi + "a", "=FIND(\"a\",A1)", 2.0},
      {hi, "=UNICODE(A1)", -1.0},
      {hi + "a", "=UNICODE(A1)", -1.0},
      {lo, "=UNICODE(A1)", 56832.0},
      {lo + "a", "=UNICODE(A1)", 56832.0},
      {hi, "=LENB(A1)", 1.0},
      {hi + "a", "=LENB(A1)", 2.0},
      {"a" + hi + "b", "=LENB(A1)", 3.0},
      {"\xF0\x9F\x98\x80", "=LENB(A1)", 2.0},
  };
  for (const auto& c : cases) {
    Workbook wb = Workbook::create_for_profile(mac_365_ja_jp_profile());
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_text(0U, 0U, 0U, c.text)));
    const Value v = EvalSourceIn(c.formula, wb, wb.sheet(0));
    if (c.expected < 0.0) {
      ASSERT_TRUE(v.is_error()) << c.formula;
      EXPECT_EQ(v.as_error(), ErrorCode::Value) << c.formula;
    } else {
      ASSERT_TRUE(v.is_number()) << c.formula;
      EXPECT_EQ(v.as_number(), c.expected) << c.formula;
    }
  }
}

// Compatibility Version 1 counts every lone surrogate as one UTF-16 unit, a
// trailing high one included; UNICODE keeps its rule.
TEST(BuiltinsText2Surrogate, LoneSurrogateVersion1Rules) {
  const std::string hi = "\xED\xA0\xBD";
  const std::string lo = "\xED\xB8\x80";
  const struct {
    std::string text;
    const char* formula;
    double expected;  // negative: #VALUE!
  } cases[] = {
      {hi, "=LEN(A1)", 1.0},
      {"a" + hi, "=LEN(A1)", 2.0},
      {hi + hi, "=LEN(A1)", 2.0},
      {lo + hi, "=LEN(A1)", 2.0},
      {hi, "=LEN(LEFT(A1,1))", 1.0},
      {hi + "a", "=LEN(LEFT(A1,1))", 1.0},
      {"a" + hi + "b", "=LEN(LEFT(A1,2))", 2.0},
      {"a" + hi, "=LEN(RIGHT(A1,1))", 1.0},
      {hi + hi, "=LEN(MID(A1,2,1))", 1.0},
      {"a" + hi, "=LEN(REPLACE(A1,2,1,\"\"))", 1.0},
      {hi, "=SEARCH(\"?\",A1)", 1.0},
      {hi + "a", "=FIND(\"a\",A1)", 2.0},
      {hi, "=UNICODE(A1)", -1.0},
      {lo, "=UNICODE(A1)", 56832.0},
      {hi, "=LENB(A1)", 1.0},
      {"a" + hi + "b", "=LENB(A1)", 3.0},
  };
  for (const auto& c : cases) {
    Workbook wb = Workbook::create_for_profile(mac_365_ja_jp_profile());
    ASSERT_TRUE(static_cast<bool>(wb.set_compatibility_version(1U)));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_text(0U, 0U, 0U, c.text)));
    const Value v = EvalSourceIn(c.formula, wb, wb.sheet(0));
    if (c.expected < 0.0) {
      ASSERT_TRUE(v.is_error()) << c.formula;
      EXPECT_EQ(v.as_error(), ErrorCode::Value) << c.formula;
    } else {
      ASSERT_TRUE(v.is_number()) << c.formula;
      EXPECT_EQ(v.as_number(), c.expected) << c.formula;
    }
  }
}

}  // namespace
}  // namespace eval
}  // namespace formulon
