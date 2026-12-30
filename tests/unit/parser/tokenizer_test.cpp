//
// Unit tests for the Excel formula tokenizer. Each group exercises a
// specific syntactic family.
//
// Note on token lifetimes: `Token::text` (for String / SheetName) references
// arena memory owned by the producing `Tokenizer`. Tests therefore keep the
// `Tokenizer` alive on the stack and read `tokens()` by `const&`.

#include "parser/tokenizer.h"

#include <cmath>
#include <cstdint>
#include <string>
#include <utility>
#include <vector>

#include "excel_locale.h"
#include "excel_profile.h"
#include "gtest/gtest.h"
#include "parser/lexer_error.h"
#include "parser/token.h"
#include "value.h"

namespace formulon {
namespace parser {
namespace {

// Copies every token's `kind` (including the terminating Eof) into a vector
// so structural expectations remain succinct. Safe to return: copying kinds
// does not require arena memory to stay alive.
std::vector<TokenKind> KindsOf(std::string_view src, TokenizerOptions opts = {}) {
  Tokenizer t(src, opts);
  const auto& v = t.tokens();
  std::vector<TokenKind> kinds;
  kinds.reserve(v.size());
  for (const auto& tok : v) {
    kinds.push_back(tok.kind);
  }
  return kinds;
}

// ---------------------------------------------------------------------------
// NumberLiterals
// ---------------------------------------------------------------------------

TEST(TokenizerNumberLiterals, SimpleInteger) {
  Tokenizer tz("42");
  const auto& v = tz.tokens();
  ASSERT_EQ(v.size(), 2u);  // Number + Eof
  EXPECT_EQ(v[0].kind, TokenKind::Number);
  EXPECT_EQ(v[0].number, 42.0);
  EXPECT_TRUE(v[0].is_integer);
}

TEST(TokenizerNumberLiterals, Decimal) {
  Tokenizer tz("3.14");
  const auto& v = tz.tokens();
  ASSERT_EQ(v.size(), 2u);
  EXPECT_EQ(v[0].kind, TokenKind::Number);
  EXPECT_DOUBLE_EQ(v[0].number, 3.14);
  EXPECT_FALSE(v[0].is_integer);
}

TEST(TokenizerNumberLiterals, LeadingDot) {
  Tokenizer tz(".5");
  const auto& v = tz.tokens();
  ASSERT_EQ(v.size(), 2u);
  EXPECT_EQ(v[0].kind, TokenKind::Number);
  EXPECT_DOUBLE_EQ(v[0].number, 0.5);
  EXPECT_FALSE(v[0].is_integer);
}

TEST(TokenizerNumberLiterals, TrailingDot) {
  // `1.` -- an empty fractional part -- is a valid Excel literal equal to 1,
  // not the degenerate case `RejectBareDot` below covers.
  Tokenizer tz("1.");
  const auto& v = tz.tokens();
  ASSERT_EQ(v.size(), 2u);
  EXPECT_EQ(v[0].kind, TokenKind::Number);
  EXPECT_DOUBLE_EQ(v[0].number, 1.0);
  EXPECT_TRUE(tz.errors().empty());
}

TEST(TokenizerNumberLiterals, LowerExponent) {
  Tokenizer tz("1e5");
  const auto& v = tz.tokens();
  ASSERT_EQ(v.size(), 2u);
  EXPECT_EQ(v[0].kind, TokenKind::Number);
  EXPECT_DOUBLE_EQ(v[0].number, 1e5);
  EXPECT_FALSE(v[0].is_integer);
}

TEST(TokenizerNumberLiterals, UpperExponentSigned) {
  Tokenizer tz("1.5E-3");
  const auto& v = tz.tokens();
  ASSERT_EQ(v.size(), 2u);
  EXPECT_EQ(v[0].kind, TokenKind::Number);
  EXPECT_DOUBLE_EQ(v[0].number, 1.5e-3);
}

TEST(TokenizerNumberLiterals, Zero) {
  Tokenizer tz("0");
  const auto& v = tz.tokens();
  ASSERT_EQ(v.size(), 2u);
  EXPECT_EQ(v[0].kind, TokenKind::Number);
  EXPECT_EQ(v[0].number, 0.0);
  EXPECT_TRUE(v[0].is_integer);
}

TEST(TokenizerNumberLiterals, OneMillion) {
  Tokenizer tz("1000000");
  const auto& v = tz.tokens();
  ASSERT_EQ(v.size(), 2u);
  EXPECT_EQ(v[0].kind, TokenKind::Number);
  EXPECT_EQ(v[0].number, 1000000.0);
  EXPECT_TRUE(v[0].is_integer);
}

TEST(TokenizerNumberLiterals, RejectEmptyExponent) {
  Tokenizer tz("1e");
  (void)tz.tokens();
  ASSERT_FALSE(tz.errors().empty());
  EXPECT_EQ(tz.errors().front().code, LexerErrorCode::InvalidNumberLiteral);
}

TEST(TokenizerNumberLiterals, RejectDoubleDot) {
  Tokenizer tz("1.2.3");
  (void)tz.tokens();
  ASSERT_FALSE(tz.errors().empty());
  EXPECT_EQ(tz.errors().front().code, LexerErrorCode::InvalidNumberLiteral);
}

namespace {

void ExpectLiteralRejected(const char* lex) {
  Tokenizer tz(lex);
  (void)tz.tokens();
  ASSERT_FALSE(tz.errors().empty()) << lex;
  EXPECT_EQ(tz.errors().front().code, LexerErrorCode::InvalidNumberLiteral) << lex;
}

void ExpectLiteralValue(const std::string& lex, double expected) {
  Tokenizer tz(lex);
  const auto& v = tz.tokens();
  ASSERT_EQ(v.size(), 2u) << lex;
  EXPECT_EQ(v[0].kind, TokenKind::Number) << lex;
  EXPECT_EQ(v[0].number, expected) << lex;
}

}  // namespace

TEST(TokenizerNumberLiterals, OverflowingLiteralIsInvalid) {
  for (const char* lex : {"1E309", "1E400", "0.2E309"}) {
    ExpectLiteralRejected(lex);
  }
}

// Stored text spells every finite number a formula holds, so a finite literal
// past the range Excel takes on entry still reads; entry refuses it.
TEST(TokenizerNumberLiterals, FiniteLiteralAboveEntryRangeReads) {
  for (const auto& [lex, expected] : {std::pair<const char*, double>{"1E308", 1e308},
                                      {"0.1E309", 1e308},
                                      {"1.5E+308", 1.5e308},
                                      {"1.79769313486231E308", 1.79769313486231e308}}) {
    Tokenizer tz(lex);
    const auto& v = tz.tokens();
    ASSERT_EQ(v.size(), 2u) << lex;
    EXPECT_EQ(v[0].kind, TokenKind::Number) << lex;
    EXPECT_TRUE(tz.errors().empty()) << lex;
    EXPECT_DOUBLE_EQ(v[0].number, expected) << lex;
  }
}

TEST(TokenizerNumberLiterals, LeadingDigitBelowRangeIsInvalid) {
  for (const char* lex : {"1E-400", "2.5E-310", "1E-320", "1E-310", "4.9E-324"}) {
    ExpectLiteralRejected(lex);
  }
}

TEST(TokenizerNumberLiterals, LargestInRangeLiteralIsAccepted) {
  ExpectLiteralValue("9.99999999999999E307", 9.99999999999999e307);
}

TEST(TokenizerNumberLiterals, MagnitudeBelowSmallestNormalIsZero) {
  for (const char* lex : {"1E-308", "1E-309", "2.2250738585072014E-308", "0E-400", "0"}) {
    ExpectLiteralValue(lex, 0.0);
  }
}

TEST(TokenizerNumberLiterals, SmallestNormalIsKeptExactly) {
  ExpectLiteralValue("2.22507385850721E-308", 2.22507385850721e-308);
}

TEST(TokenizerNumberLiterals, LongLiteralKeepsFifteenSignificantDigits) {
  ExpectLiteralValue(std::string("1234567890123456789012345678901234567890123456789012345678901234567890"),
                     1.23456789012345e69);
  ExpectLiteralValue("0." + std::string(100, '0') + "1", 1e-101);
}

TEST(TokenizerNumberLiterals, MagnitudeAboveDblMinIsKeptExactly) {
  // `2.3E-308` is above DBL_MIN and must survive as a genuine (non-flushed)
  // double, matching Excel.
  Tokenizer tz("2.3E-308");
  const auto& v = tz.tokens();
  ASSERT_EQ(v.size(), 2u);
  EXPECT_EQ(v[0].kind, TokenKind::Number);
  EXPECT_DOUBLE_EQ(v[0].number, 2.3e-308);
}

TEST(TokenizerNumberLiterals, RejectTrailingSignOnly) {
  Tokenizer tz("1e+");
  (void)tz.tokens();
  ASSERT_FALSE(tz.errors().empty());
  EXPECT_EQ(tz.errors().front().code, LexerErrorCode::InvalidNumberLiteral);
}

TEST(TokenizerNumberLiterals, RejectBareDot) {
  // A lone '.' is not dispatched to scan_number (the main loop requires a
  // following digit), so it falls through as InvalidCharacter.
  Tokenizer tz(".");
  (void)tz.tokens();
  ASSERT_FALSE(tz.errors().empty());
}

TEST(TokenizerNumberLiterals, FifteenSignificantDigitTruncation) {
  // Excel stores at most 15 significant digits; digits past the fifteenth
  // are zeroed (truncation + zero-fill, not rounding). These are the four
  // oracle-divergence literals plus two that need no truncation.
  struct Case {
    const char* literal;
    double expected;
  };
  const Case cases[] = {
      {"1234567890123456", 1234567890123450.0},       {"99999999999999990000", 99999999999999900000.0},
      {"12345678901234567", 12345678901234500.0},     {"1.23456789012345678", 1.23456789012345},
      {"0.000000007123456", 0.000000007123456},  // 7 sig digits, unchanged
      {"1000000000000000000", 1000000000000000000.0},
  };
  for (const auto& c : cases) {
    Tokenizer tz(c.literal);
    const auto& v = tz.tokens();
    ASSERT_EQ(v.size(), 2u) << c.literal;  // Number + Eof
    EXPECT_EQ(v[0].kind, TokenKind::Number) << c.literal;
    EXPECT_DOUBLE_EQ(v[0].number, c.expected) << c.literal;
    EXPECT_TRUE(tz.errors().empty()) << c.literal;
  }
}

// ---------------------------------------------------------------------------
// StringLiterals
// ---------------------------------------------------------------------------

TEST(TokenizerStringLiterals, Plain) {
  Tokenizer tz("\"abc\"");
  const auto& v = tz.tokens();
  ASSERT_EQ(v.size(), 2u);
  EXPECT_EQ(v[0].kind, TokenKind::String);
  EXPECT_EQ(std::string(v[0].text), "abc");
}

TEST(TokenizerStringLiterals, Empty) {
  Tokenizer tz("\"\"");
  const auto& v = tz.tokens();
  ASSERT_EQ(v.size(), 2u);
  EXPECT_EQ(v[0].kind, TokenKind::String);
  EXPECT_EQ(std::string(v[0].text), "");
}

TEST(TokenizerStringLiterals, DoubleQuoteEscape) {
  Tokenizer tz("\"a\"\"b\"");
  const auto& v = tz.tokens();
  ASSERT_EQ(v.size(), 2u);
  EXPECT_EQ(v[0].kind, TokenKind::String);
  EXPECT_EQ(std::string(v[0].text), "a\"b");
}

TEST(TokenizerStringLiterals, Japanese) {
  Tokenizer tz("\"\xE6\x97\xA5\xE6\x9C\xAC\xE8\xAA\x9E\"");  // "日本語"
  const auto& v = tz.tokens();
  ASSERT_EQ(v.size(), 2u);
  EXPECT_EQ(v[0].kind, TokenKind::String);
  EXPECT_EQ(std::string(v[0].text), "\xE6\x97\xA5\xE6\x9C\xAC\xE8\xAA\x9E");
}

TEST(TokenizerStringLiterals, Unterminated) {
  Tokenizer tz("\"abc");
  (void)tz.tokens();
  ASSERT_FALSE(tz.errors().empty());
  EXPECT_EQ(tz.errors().front().code, LexerErrorCode::UnterminatedString);
}

// ---------------------------------------------------------------------------
// BoolLiterals
// ---------------------------------------------------------------------------

TEST(TokenizerBoolLiterals, UpperTrue) {
  Tokenizer tz("TRUE");
  const auto& v = tz.tokens();
  ASSERT_EQ(v.size(), 2u);
  EXPECT_EQ(v[0].kind, TokenKind::Bool);
  EXPECT_TRUE(v[0].boolean);
}

TEST(TokenizerBoolLiterals, LowerFalse) {
  Tokenizer tz("false");
  const auto& v = tz.tokens();
  ASSERT_EQ(v.size(), 2u);
  EXPECT_EQ(v[0].kind, TokenKind::Bool);
  EXPECT_FALSE(v[0].boolean);
}

TEST(TokenizerBoolLiterals, MixedTrue) {
  Tokenizer tz("True");
  const auto& v = tz.tokens();
  ASSERT_EQ(v.size(), 2u);
  EXPECT_EQ(v[0].kind, TokenKind::Bool);
  EXPECT_TRUE(v[0].boolean);
}

// ---------------------------------------------------------------------------
// ErrorLiterals
// ---------------------------------------------------------------------------

TEST(TokenizerErrorLiterals, AllSeventeen) {
  const struct {
    const char* text;
    ErrorCode code;
  } cases[] = {
      {"#NULL!", ErrorCode::Null},       {"#DIV/0!", ErrorCode::Div0},
      {"#VALUE!", ErrorCode::Value},     {"#REF!", ErrorCode::Ref},
      {"#NAME?", ErrorCode::Name},       {"#NUM!", ErrorCode::Num},
      {"#N/A", ErrorCode::NA},           {"#GETTING_DATA", ErrorCode::GettingData},
      {"#SPILL!", ErrorCode::Spill},     {"#CALC!", ErrorCode::Calc},
      {"#FIELD!", ErrorCode::Field},     {"#BLOCKED!", ErrorCode::Blocked},
      {"#CONNECT!", ErrorCode::Connect}, {"#EXTERNAL!", ErrorCode::External},
      {"#BUSY!", ErrorCode::Busy},       {"#PYTHON!", ErrorCode::Python},
      {"#UNKNOWN!", ErrorCode::Unknown},
  };
  for (const auto& c : cases) {
    Tokenizer tz(c.text);
    const auto& v = tz.tokens();
    ASSERT_EQ(v.size(), 2u) << c.text;
    EXPECT_EQ(v[0].kind, TokenKind::ErrorLiteral) << c.text;
    EXPECT_EQ(v[0].error_code, c.code) << c.text;
    EXPECT_TRUE(tz.errors().empty()) << c.text;
  }
}

TEST(TokenizerErrorLiterals, InvalidSpelling) {
  Tokenizer tz("#NOPE!");
  (void)tz.tokens();
  ASSERT_FALSE(tz.errors().empty());
  EXPECT_EQ(tz.errors().front().code, LexerErrorCode::InvalidErrorLiteral);
}

TEST(TokenizerErrorLiterals, LongestPrefixLeavesTrailingOperator) {
  // Excel rewrites operands of a deleted column into `#REF!` literals, so a
  // surviving formula reads `#REF!/2`. The scanner must commit on the
  // literal and leave the `/2` for the main loop instead of treating the
  // whole run as an invalid spelling.
  Tokenizer tz("#REF!/2");
  const auto& v = tz.tokens();
  ASSERT_EQ(v.size(), 4u);  // ErrorLiteral, Slash, Number, Eof
  EXPECT_EQ(v[0].kind, TokenKind::ErrorLiteral);
  EXPECT_EQ(v[0].error_code, ErrorCode::Ref);
  EXPECT_EQ(v[1].kind, TokenKind::Slash);
  EXPECT_EQ(v[2].kind, TokenKind::Number);
  EXPECT_TRUE(tz.errors().empty());
}

TEST(TokenizerErrorLiterals, NaFollowedBySlashReference) {
  // `#N/A/B1`: the four-byte `#N/A` matches, leaving `/B1`. The trailing
  // `/` after the literal must not be folded into the error run.
  Tokenizer tz("#N/A/B1");
  const auto& v = tz.tokens();
  ASSERT_EQ(v.size(), 4u);  // ErrorLiteral, Slash, CellRef, Eof
  EXPECT_EQ(v[0].kind, TokenKind::ErrorLiteral);
  EXPECT_EQ(v[0].error_code, ErrorCode::NA);
  EXPECT_EQ(v[1].kind, TokenKind::Slash);
  EXPECT_EQ(v[2].kind, TokenKind::CellRef);
  EXPECT_TRUE(tz.errors().empty());
}

TEST(TokenizerErrorLiterals, DivZeroWithTrailingSlashReference) {
  // `#DIV/0!/A1`: `#DIV/0!` itself contains a `/`, so the match must span
  // the whole literal (7 bytes) and only then leave `/A1`.
  Tokenizer tz("#DIV/0!/A1");
  const auto& v = tz.tokens();
  ASSERT_EQ(v.size(), 4u);  // ErrorLiteral, Slash, CellRef, Eof
  EXPECT_EQ(v[0].kind, TokenKind::ErrorLiteral);
  EXPECT_EQ(v[0].error_code, ErrorCode::Div0);
  EXPECT_EQ(std::string(v[0].lexeme), "#DIV/0!");
  EXPECT_EQ(v[1].kind, TokenKind::Slash);
  EXPECT_EQ(v[2].kind, TokenKind::CellRef);
  EXPECT_TRUE(tz.errors().empty());
}

TEST(TokenizerErrorLiterals, AllVariantsFollowedByOperator) {
  // Every catalog literal immediately followed by `+1` must tokenize as
  // ErrorLiteral, Plus, Number, Eof.
  const char* literals[] = {
      "#NULL!", "#DIV/0!", "#VALUE!",   "#REF!",     "#NAME?",     "#NUM!",  "#N/A",     "#GETTING_DATA", "#SPILL!",
      "#CALC!", "#FIELD!", "#BLOCKED!", "#CONNECT!", "#EXTERNAL!", "#BUSY!", "#PYTHON!", "#UNKNOWN!",
  };
  for (const char* lit : literals) {
    const std::string src = std::string(lit) + "+1";
    Tokenizer tz(src);
    const auto& v = tz.tokens();
    ASSERT_EQ(v.size(), 4u) << lit;
    EXPECT_EQ(v[0].kind, TokenKind::ErrorLiteral) << lit;
    EXPECT_EQ(std::string(v[0].lexeme), lit) << lit;
    EXPECT_EQ(v[1].kind, TokenKind::Plus) << lit;
    EXPECT_EQ(v[2].kind, TokenKind::Number) << lit;
    EXPECT_TRUE(tz.errors().empty()) << lit;
  }
}

// ---------------------------------------------------------------------------
// Identifiers
// ---------------------------------------------------------------------------

TEST(TokenizerIdentifiers, Simple) {
  Tokenizer tz("sum");
  const auto& v = tz.tokens();
  ASSERT_EQ(v.size(), 2u);
  EXPECT_EQ(v[0].kind, TokenKind::Ident);
  EXPECT_EQ(std::string(v[0].lexeme), "sum");
}

TEST(TokenizerIdentifiers, WithDigitsAndUnderscore) {
  Tokenizer tz("MyVar_1");
  const auto& v = tz.tokens();
  ASSERT_EQ(v.size(), 2u);
  EXPECT_EQ(v[0].kind, TokenKind::Ident);
  EXPECT_EQ(std::string(v[0].lexeme), "MyVar_1");
}

TEST(TokenizerIdentifiers, Japanese) {
  Tokenizer tz("\xE6\x97\xA5\xE6\x9C\xAC\xE8\xAA\x9E\xE9\x96\xA2\xE6\x95\xB0");  // "日本語関数"
  const auto& v = tz.tokens();
  ASSERT_EQ(v.size(), 2u);
  EXPECT_EQ(v[0].kind, TokenKind::Ident);
}

TEST(TokenizerIdentifiers, BackslashStartIsExcelsThirdLegalNameCharacter) {
  // Excel's name-manager rule accepts a letter, underscore, or backslash as
  // the first character of a defined name.
  Tokenizer tz("\\foo");
  const auto& v = tz.tokens();
  ASSERT_EQ(v.size(), 2u);
  EXPECT_EQ(v[0].kind, TokenKind::Ident);
  EXPECT_EQ(std::string(v[0].lexeme), "\\foo");
  EXPECT_TRUE(tz.errors().empty());
}

// Excel accepts `?` anywhere after a name's first character: a dialog-form call
// `Zzq?(1)`, a bare `Zzq?`, `A?B`, `A1?`.
TEST(TokenizerIdentifiers, QuestionMarkContinuesAName) {
  for (const char* src : {"ABS?", "Zzq??", "A?B", "A1?", "R?", "_xlfn.Zzq?"}) {
    Tokenizer tz(src);
    const auto& v = tz.tokens();
    ASSERT_EQ(v.size(), 2u) << src;
    EXPECT_EQ(v[0].kind, TokenKind::Ident) << src;
    EXPECT_EQ(std::string(v[0].lexeme), src);
    EXPECT_TRUE(tz.errors().empty()) << src;
  }
  EXPECT_EQ(KindsOf("Zzq?(1)"), (std::vector<TokenKind>{TokenKind::Ident, TokenKind::LParen, TokenKind::Number,
                                                        TokenKind::RParen, TokenKind::Eof}));
}

TEST(TokenizerIdentifiers, QuestionMarkNeverStartsAName) {
  Tokenizer tz("?A");
  ASSERT_FALSE(tz.tokens().empty());
  ASSERT_FALSE(tz.errors().empty());
  EXPECT_EQ(tz.errors().front().code, LexerErrorCode::InvalidCharacter);
  EXPECT_EQ(tz.errors().front().range.start, 0u);
  EXPECT_EQ(tz.errors().front().range.end, 1u);
}

TEST(TokenizerIdentifiers, QuestionMarkNeverEndsASheetQualifier) {
  for (const char* src : {"Zq?!A1"}) {
    Tokenizer tz(src);
    ASSERT_FALSE(tz.tokens().empty()) << src;
    EXPECT_EQ(tz.tokens()[0].kind, TokenKind::Ident) << src;
    EXPECT_EQ(tz.tokens()[0].lexeme.find('?'), std::string_view::npos) << src;
    ASSERT_FALSE(tz.errors().empty()) << src;
    EXPECT_EQ(tz.errors().front().code, LexerErrorCode::InvalidCharacter) << src;
    EXPECT_EQ(tz.errors().front().range.start, 2u) << src;
  }
}

TEST(TokenizerIdentifiers, QuestionMarkInsideStringsAndErrorsIsUnchanged) {
  EXPECT_EQ(KindsOf("\"a?b\""), (std::vector<TokenKind>{TokenKind::String, TokenKind::Eof}));
  EXPECT_EQ(KindsOf("#NAME?"), (std::vector<TokenKind>{TokenKind::ErrorLiteral, TokenKind::Eof}));
}

TEST(TokenizerIdentifiers, XlfnPrefix) {
  Tokenizer tz("_xlfn.FILTER");
  const auto& v = tz.tokens();
  ASSERT_EQ(v.size(), 2u);
  EXPECT_EQ(v[0].kind, TokenKind::Ident);
  EXPECT_EQ(std::string(v[0].lexeme), "_xlfn.FILTER");
}

// ---------------------------------------------------------------------------
// CellRefs
// ---------------------------------------------------------------------------

TEST(TokenizerCellRefs, Bare) {
  Tokenizer tz("A1");
  const auto& v = tz.tokens();
  ASSERT_EQ(v.size(), 2u);
  EXPECT_EQ(v[0].kind, TokenKind::CellRef);
  EXPECT_EQ(std::string(v[0].lexeme), "A1");
}

TEST(TokenizerCellRefs, FullyAnchored) {
  Tokenizer tz("$A$1");
  const auto& v = tz.tokens();
  ASSERT_EQ(v.size(), 2u);
  EXPECT_EQ(v[0].kind, TokenKind::CellRef);
  EXPECT_EQ(std::string(v[0].lexeme), "$A$1");
}

TEST(TokenizerCellRefs, ExcelMaxima) {
  Tokenizer tz("XFD1048576");
  const auto& v = tz.tokens();
  ASSERT_EQ(v.size(), 2u);
  EXPECT_EQ(v[0].kind, TokenKind::CellRef);
}

TEST(TokenizerCellRefs, MixedAnchoredDouble) {
  Tokenizer tz("$AA$99");
  const auto& v = tz.tokens();
  ASSERT_EQ(v.size(), 2u);
  EXPECT_EQ(v[0].kind, TokenKind::CellRef);
  EXPECT_EQ(std::string(v[0].lexeme), "$AA$99");
}

TEST(TokenizerCellRefs, RepeatedAbsoluteAnchorIsInvalidReference) {
  Tokenizer tz("A$$1");
  const auto& v = tz.tokens();
  ASSERT_EQ(v.size(), 2u);
  EXPECT_EQ(v[0].kind, TokenKind::Invalid);
  ASSERT_EQ(tz.errors().size(), 1u);
  EXPECT_EQ(tz.errors()[0].code, LexerErrorCode::InvalidReference);
}

TEST(TokenizerCellRefs, OverflowColumn) {
  // XFE is past the column cap; falls back to Ident.
  Tokenizer tz("XFE1");
  const auto& v = tz.tokens();
  ASSERT_EQ(v.size(), 2u);
  EXPECT_EQ(v[0].kind, TokenKind::Ident);
}

TEST(TokenizerCellRefs, ColumnOnlyBecomesIdents) {
  // Documented tokenizer limitation: A:A is IDENT COLON IDENT, left for
  // the parser to promote.
  auto v = KindsOf("A:A");
  std::vector<TokenKind> expected = {TokenKind::Ident, TokenKind::Colon, TokenKind::Ident, TokenKind::Eof};
  EXPECT_EQ(v, expected);
}

TEST(TokenizerCellRefs, RowOnlyBecomesNumbers) {
  auto v = KindsOf("1:1");
  std::vector<TokenKind> expected = {TokenKind::Number, TokenKind::Colon, TokenKind::Number, TokenKind::Eof};
  EXPECT_EQ(v, expected);
}

// ---------------------------------------------------------------------------
// SheetNames
// ---------------------------------------------------------------------------

TEST(TokenizerSheetNames, Unquoted) {
  auto v = KindsOf("Sheet1!A1");
  std::vector<TokenKind> expected = {TokenKind::Ident, TokenKind::Bang, TokenKind::CellRef, TokenKind::Eof};
  EXPECT_EQ(v, expected);
}

TEST(TokenizerSheetNames, Quoted) {
  Tokenizer tz("'Sheet 1'!A1");
  const auto& v = tz.tokens();
  ASSERT_EQ(v.size(), 4u);  // SheetName + Bang + CellRef + Eof
  EXPECT_EQ(v[0].kind, TokenKind::SheetName);
  EXPECT_EQ(std::string(v[0].text), "Sheet 1");
  EXPECT_EQ(v[1].kind, TokenKind::Bang);
  EXPECT_EQ(v[2].kind, TokenKind::CellRef);
}

TEST(TokenizerSheetNames, QuotedEscape) {
  Tokenizer tz("'O''Brien'");
  const auto& v = tz.tokens();
  ASSERT_EQ(v.size(), 2u);
  EXPECT_EQ(v[0].kind, TokenKind::SheetName);
  EXPECT_EQ(std::string(v[0].text), "O'Brien");
}

TEST(TokenizerSheetNames, Unterminated) {
  Tokenizer tz("'Sheet 1");
  (void)tz.tokens();
  ASSERT_FALSE(tz.errors().empty());
  EXPECT_EQ(tz.errors().front().code, LexerErrorCode::UnterminatedSheetQuote);
}

// ---------------------------------------------------------------------------
// Operators
// ---------------------------------------------------------------------------

TEST(TokenizerOperators, AllSingleChar) {
  // `<>` is one token; everything else is one-per-byte.
  auto v = KindsOf("+-*/^%&=<>@");
  std::vector<TokenKind> expected = {
      TokenKind::Plus,      TokenKind::Minus, TokenKind::Star,  TokenKind::Slash, TokenKind::Caret, TokenKind::Percent,
      TokenKind::Ampersand, TokenKind::Eq,    TokenKind::NotEq, TokenKind::At,    TokenKind::Eof,
  };
  EXPECT_EQ(v, expected);
}

TEST(TokenizerOperators, DistinguishesCompoundComparison) {
  auto v = KindsOf("<= >= <> < > =");
  // Filter whitespace to compare operator ordering only.
  std::vector<TokenKind> kinds;
  for (auto k : v) {
    if (k != TokenKind::Whitespace) {
      kinds.push_back(k);
    }
  }
  std::vector<TokenKind> expected = {TokenKind::LtEq, TokenKind::GtEq, TokenKind::NotEq, TokenKind::Lt,
                                     TokenKind::Gt,   TokenKind::Eq,   TokenKind::Eof};
  EXPECT_EQ(kinds, expected);
}

TEST(TokenizerOperators, PlainLtAndGt) {
  auto v = KindsOf("<");
  std::vector<TokenKind> expected = {TokenKind::Lt, TokenKind::Eof};
  EXPECT_EQ(v, expected);
  v = KindsOf(">");
  expected = {TokenKind::Gt, TokenKind::Eof};
  EXPECT_EQ(v, expected);
}

// ---------------------------------------------------------------------------
// ArrayLiteral
// ---------------------------------------------------------------------------

TEST(TokenizerArrayLiteral, TwoByTwo) {
  auto v = KindsOf("{1,2;3,4}");
  std::vector<TokenKind> expected = {
      TokenKind::LBrace, TokenKind::Number, TokenKind::Comma,  TokenKind::Number, TokenKind::Semicolon,
      TokenKind::Number, TokenKind::Comma,  TokenKind::Number, TokenKind::RBrace, TokenKind::Eof,
  };
  EXPECT_EQ(v, expected);
}

// ---------------------------------------------------------------------------
// SpilledRangeOp
// ---------------------------------------------------------------------------

TEST(TokenizerSpilledRangeOp, Adjacent) {
  auto v = KindsOf("A1#");
  std::vector<TokenKind> expected = {TokenKind::CellRef, TokenKind::Hash, TokenKind::Eof};
  EXPECT_EQ(v, expected);
}

TEST(TokenizerSpilledRangeOp, WithWhitespaceBecomesInvalid) {
  // Design decision: `A1 #` - the whitespace breaks spill-adjacency, so the
  // trailing `#` falls into the error-literal scanner and is flagged as
  // InvalidErrorLiteral. The parser layer may later relax this once the
  // full spilled-range grammar is wired in at the parser layer.
  Tokenizer tz("A1 #");
  const auto& v = tz.tokens();
  ASSERT_GE(v.size(), 3u);
  EXPECT_EQ(v[0].kind, TokenKind::CellRef);
  EXPECT_EQ(v[1].kind, TokenKind::Whitespace);
  EXPECT_FALSE(tz.errors().empty());
}

// ---------------------------------------------------------------------------
// Whitespace
// ---------------------------------------------------------------------------

TEST(TokenizerWhitespace, PreservedAsToken) {
  auto v = KindsOf("A1 A2");
  std::vector<TokenKind> expected = {TokenKind::CellRef, TokenKind::Whitespace, TokenKind::CellRef, TokenKind::Eof};
  EXPECT_EQ(v, expected);
}

TEST(TokenizerIdentBytes, ContinuationByteIsNotIdentStart) {
  // Regression: U+0080..U+00BF are UTF-8 continuation bytes and must
  // not begin an identifier. is_ident_start_byte previously returned
  // true for any byte >= 0x80, which let a stray continuation slip into
  // the identifier slot and shift all subsequent tokens off by a byte.
  // A standalone continuation byte must surface as InvalidCharacter.
  Tokenizer tz(
      "\x80"
      "abc");
  (void)tz.tokens();
  ASSERT_FALSE(tz.errors().empty());
  EXPECT_EQ(tz.errors().front().code, LexerErrorCode::InvalidCharacter);
}

TEST(TokenizerIdentBytes, MidRangeContinuationByteIsNotIdentStart) {
  // 0xBF is the highest UTF-8 continuation byte; same expectation.
  Tokenizer tz(
      "\xBF"
      "abc");
  (void)tz.tokens();
  ASSERT_FALSE(tz.errors().empty());
  EXPECT_EQ(tz.errors().front().code, LexerErrorCode::InvalidCharacter);
}

TEST(TokenizerIdentBytes, TruncatedLeadByteTerminates) {
  // A lead byte with no continuation byte behind it decodes to nothing, so
  // the identifier scanner consumed zero bytes and returned to a dispatcher
  // that classified the same byte as an identifier start all over again.
  // The tokenizer appended an empty token per turn and grew without bound;
  // reaching Eof at all is the assertion.
  Tokenizer tz("\xD7");
  const std::vector<Token>& toks = tz.tokens();
  ASSERT_FALSE(toks.empty());
  EXPECT_EQ(toks.back().kind, TokenKind::Eof);
  ASSERT_FALSE(tz.errors().empty());
  EXPECT_EQ(tz.errors().front().code, LexerErrorCode::InvalidCharacter);
}

TEST(TokenizerIdentBytes, LeadByteFollowedByNonContinuationTerminates) {
  // Same non-progress path, reached with a 4-byte lead whose second byte is
  // not a continuation.
  Tokenizer tz(
      "\xF3"
      "\x0B");
  const std::vector<Token>& toks = tz.tokens();
  ASSERT_FALSE(toks.empty());
  EXPECT_EQ(toks.back().kind, TokenKind::Eof);
  ASSERT_FALSE(tz.errors().empty());
  EXPECT_EQ(tz.errors().front().code, LexerErrorCode::InvalidCharacter);
}

TEST(TokenizerIdentBytes, TruncatedLeadByteDoesNotSwallowWhatFollows) {
  // Consuming exactly one byte keeps the rest of the formula tokenizable,
  // so a malformed prefix degrades the input instead of destroying it.
  Tokenizer tz(
      "\xD7"
      "A1");
  const std::vector<Token>& toks = tz.tokens();
  ASSERT_GE(toks.size(), 2U);
  EXPECT_EQ(toks.front().kind, TokenKind::CellRef);
  EXPECT_EQ(toks.front().lexeme, "A1");
}

TEST(TokenizerWhitespace, FullwidthSpaceIsInvalid) {
  // U+3000 is three UTF-8 bytes (E3 80 80) and must be flagged.
  Tokenizer tz(
      "\xE3\x80\x80"
      "A1");
  (void)tz.tokens();
  ASSERT_FALSE(tz.errors().empty());
  const LexerError& err = tz.errors().front();
  EXPECT_EQ(err.code, LexerErrorCode::InvalidCharacter);
  // The fullwidth space is the very first codepoint (one UTF-16 unit), so
  // the range must start at 0, not at whatever position a stale
  // `mark_start()` from a previous token would have left behind.
  EXPECT_EQ(err.range.start, 0u);
  EXPECT_EQ(err.range.end, 1u);
}

// ---------------------------------------------------------------------------
// BOMHandling
// ---------------------------------------------------------------------------

TEST(TokenizerBomHandling, Utf8BomAtStartSkipped) {
  Tokenizer tz(
      "\xEF\xBB\xBF"
      "A1");
  const auto& v = tz.tokens();
  ASSERT_EQ(v.size(), 2u);  // CellRef + Eof
  EXPECT_EQ(v[0].kind, TokenKind::CellRef);
  EXPECT_TRUE(tz.errors().empty());
}

TEST(TokenizerBomHandling, Utf16LeBomAtStartSkipped) {
  Tokenizer tz(
      "\xFF\xFE"
      "A1");
  const auto& v = tz.tokens();
  ASSERT_EQ(v.size(), 2u);
  EXPECT_EQ(v[0].kind, TokenKind::CellRef);
  EXPECT_TRUE(tz.errors().empty());
}

TEST(TokenizerBomHandling, MidInputBomIsInvalid) {
  Tokenizer tz(
      "A1\xEF\xBB\xBF"
      "B2");
  (void)tz.tokens();
  ASSERT_FALSE(tz.errors().empty());
  const LexerError& err = tz.errors().front();
  EXPECT_EQ(err.code, LexerErrorCode::InvalidCharacter);
  // "A1" occupies UTF-16 units [0,2); the BOM starts right after it.
  EXPECT_EQ(err.range.start, 2u);
  EXPECT_EQ(err.range.end, 3u);
}

TEST(TokenizerBomHandling, MidInputBomDoesNotDesyncSubsequentOffsets) {
  // Regression: a manual `byte_pos_ += 3` in the mid-input BOM branch never
  // advanced `utf16_pos_`, so every token after the BOM reported a UTF-16
  // offset one code unit behind its real position (colliding with the
  // BOM's own range instead of following it).
  Tokenizer tz(
      "A1\xEF\xBB\xBF"
      "B2");
  const auto& v = tz.tokens();
  ASSERT_EQ(v.size(), 3u);  // CellRef("A1"), CellRef("B2"), Eof -- the BOM emits no token.
  EXPECT_EQ(v[0].kind, TokenKind::CellRef);
  EXPECT_EQ(v[0].range.start, 0u);
  EXPECT_EQ(v[0].range.end, 2u);
  EXPECT_EQ(v[1].kind, TokenKind::CellRef);
  EXPECT_EQ(v[1].range.start, 3u);
  EXPECT_EQ(v[1].range.end, 5u);
}

// ---------------------------------------------------------------------------
// SurrogatePairOffsets
// ---------------------------------------------------------------------------

TEST(TokenizerSurrogatePairOffsets, EmojiInsideString) {
  // U+1F600 is 4 UTF-8 bytes and 2 UTF-16 code units. Plus two quotes:
  // "\"\xF0\x9F\x98\x80\"" spans 1 + 2 + 1 = 4 UTF-16 units.
  Tokenizer tz("\"\xF0\x9F\x98\x80\"");
  const auto& v = tz.tokens();
  ASSERT_EQ(v.size(), 2u);
  EXPECT_EQ(v[0].kind, TokenKind::String);
  EXPECT_EQ(v[0].range.start, 0u);
  EXPECT_EQ(v[0].range.end, 4u);
  EXPECT_EQ(v[1].range.start, 4u);
  EXPECT_EQ(v[1].range.end, 4u);
}

// ---------------------------------------------------------------------------
// ErrorRanges
// ---------------------------------------------------------------------------
// `Tokenizer::record_error` is documented to produce a range covering
// [err_start, byte_pos_) in UTF-16 code units. These probe the
// unclassifiable-byte default branch directly (the other stale-mark_start
// branches -- excessive length, mid-input BOM, fullwidth space -- are
// covered next to their own token-family tests above).

TEST(TokenizerErrorRanges, InvalidByteRangePointsAtOffendingByte) {
  // 0x01 (SOH) is not a valid formula byte anywhere. "A1+" is 3 ASCII
  // bytes / UTF-16 units, so the offending byte's range must be [3,4),
  // not the position of the preceding '+' token (the stale-`mark_start()`
  // bug pointed the squiggle one token too early).
  Tokenizer tz(
      "A1+\x01"
      "+B2");
  const auto& v = tz.tokens();
  // CellRef("A1"), Plus, [invalid byte: no token], Plus, CellRef("B2"), Eof.
  ASSERT_EQ(v.size(), 5u);
  ASSERT_FALSE(tz.errors().empty());
  const LexerError& err = tz.errors().front();
  EXPECT_EQ(err.code, LexerErrorCode::InvalidCharacter);
  EXPECT_EQ(err.range.start, 3u);
  EXPECT_EQ(err.range.end, 4u);
  // The token stream past the invalid byte must stay correctly offset.
  EXPECT_EQ(v[2].kind, TokenKind::Plus);
  EXPECT_EQ(v[2].range.start, 4u);
  EXPECT_EQ(v[3].kind, TokenKind::CellRef);
  EXPECT_EQ(v[3].range.start, 5u);
  EXPECT_EQ(v[3].range.end, 7u);
}

// ---------------------------------------------------------------------------
// ExcessiveLength
// ---------------------------------------------------------------------------

TEST(TokenizerExcessiveLength, Truncates) {
  TokenizerOptions opts;
  opts.max_formula_length_utf16 = 5;
  // Token boundaries land on the cap, so the main loop stops on it.
  Tokenizer tz("A B C D E F G H", opts);
  (void)tz.tokens();
  ASSERT_FALSE(tz.errors().empty());
  const LexerError& err = tz.errors().front();
  EXPECT_EQ(err.code, LexerErrorCode::ExcessiveLength);
  // Regression: the cap branch never called `mark_start()` before jumping
  // `byte_pos_` to the end of source, so the range's start carried over
  // from whichever earlier token happened to call `mark_start()` last
  // (here, "E" at [4,5)) instead of the cap boundary itself.
  EXPECT_EQ(err.range.start, 5u);
  EXPECT_EQ(err.range.end, 5u);
}

TEST(TokenizerExcessiveLength, SingleOversizedIdentifierIsCapped) {
  TokenizerOptions opts;
  opts.max_formula_length_utf16 = 5;
  // One unbroken identifier: the scanner runs to the end of the input
  // without ever re-entering the main loop, so nothing but an up-front
  // bound can stop it at the cap.
  Tokenizer tz("ABCDEFGHIJKLMNOP", opts);
  const std::vector<Token>& toks = tz.tokens();
  ASSERT_FALSE(toks.empty());
  EXPECT_EQ(toks.front().lexeme, "ABCDE");
  EXPECT_EQ(toks.back().kind, TokenKind::Eof);
  EXPECT_EQ(toks.back().range.end, 5u);
  ASSERT_FALSE(tz.errors().empty());
  EXPECT_EQ(tz.errors().front().code, LexerErrorCode::ExcessiveLength);
}

TEST(TokenizerExcessiveLength, SingleOversizedStringLiteralIsCapped) {
  TokenizerOptions opts;
  opts.max_formula_length_utf16 = 5;
  // Same shape through the string scanner. Cutting the literal leaves it
  // unterminated, which is the honest reading of a formula that exceeds
  // what Excel itself accepts.
  Tokenizer tz("\"ABCDEFGHIJKLMNOP\"", opts);
  (void)tz.tokens();
  ASSERT_FALSE(tz.errors().empty());
  bool saw_excessive_length = false;
  for (const LexerError& err : tz.errors()) {
    saw_excessive_length = saw_excessive_length || err.code == LexerErrorCode::ExcessiveLength;
  }
  EXPECT_TRUE(saw_excessive_length);
}

TEST(TokenizerExcessiveLength, MultibyteRunStopsNearTheCap) {
  TokenizerOptions opts;
  opts.max_formula_length_utf16 = 4;
  // Each emoji is one codepoint but two UTF-16 units, so the cap falls on
  // a surrogate pair. Cutting on the codepoint boundary keeps the token
  // stream well-formed rather than splitting a character in half.
  Tokenizer tz("\"\xF0\x9F\x98\x80\xF0\x9F\x98\x80\xF0\x9F\x98\x80\"", opts);
  (void)tz.tokens();
  ASSERT_FALSE(tz.errors().empty());
  bool saw_excessive_length = false;
  for (const LexerError& err : tz.errors()) {
    saw_excessive_length = saw_excessive_length || err.code == LexerErrorCode::ExcessiveLength;
  }
  EXPECT_TRUE(saw_excessive_length);
}

TEST(TokenizerExcessiveLength, DefaultCapMatchesExcelsFormulaLengthLimit) {
  // Excel 365's real per-formula ceiling is 8,192 characters (Microsoft 365
  // Excel specifications and limits; see tests/divergence.yaml's
  // left_associative_chain_default_depth_cap entry). A formula one character over that limit
  // is truncated with ExcessiveLength using the *default* options, and one
  // at exactly the limit is accepted.
  {
    const std::string over(8193, 'a');
    Tokenizer tz(over);
    (void)tz.tokens();
    ASSERT_FALSE(tz.errors().empty());
    EXPECT_EQ(tz.errors().front().code, LexerErrorCode::ExcessiveLength);
  }
  {
    const std::string at_cap(8192, 'a');
    Tokenizer tz(at_cap);
    (void)tz.tokens();
    EXPECT_TRUE(tz.errors().empty());
  }
}

TEST(TokenizerExcessiveLength, InputAtExactlyTheCapIsAccepted) {
  TokenizerOptions opts;
  opts.max_formula_length_utf16 = 5;
  // The bound must not fire one unit early: an identifier of exactly the
  // cap length is a legal formula.
  Tokenizer tz("ABCDE", opts);
  const std::vector<Token>& toks = tz.tokens();
  ASSERT_GE(toks.size(), 2U);
  EXPECT_EQ(toks.front().lexeme, "ABCDE");
  EXPECT_TRUE(tz.errors().empty());
}

// ---------------------------------------------------------------------------
// Locale-aware lexing
// ---------------------------------------------------------------------------

TokenizerOptions LocaleOptions(ExcelLocale locale) {
  TokenizerOptions opts;
  opts.locale = &locale_facts(ExcelProfile{ExcelHost::kMac365, locale});
  return opts;
}

TEST(TokenizerLocale, ListSeparatorAndDecimalPoint) {
  for (const ExcelLocale locale : {ExcelLocale::kDeDE, ExcelLocale::kFrFR}) {
    Tokenizer tz("SUMME(1,5;2)", LocaleOptions(locale));
    const auto& v = tz.tokens();
    ASSERT_EQ(v.size(), 7u);
    EXPECT_EQ(v[0].kind, TokenKind::Ident);
    EXPECT_EQ(v[1].kind, TokenKind::LParen);
    EXPECT_EQ(v[2].kind, TokenKind::Number);
    EXPECT_EQ(v[2].lexeme, "1,5");
    EXPECT_DOUBLE_EQ(v[2].number, 1.5);
    EXPECT_FALSE(v[2].is_integer);
    EXPECT_EQ(v[3].kind, TokenKind::Comma);
    EXPECT_EQ(v[4].kind, TokenKind::Number);
    EXPECT_EQ(v[5].kind, TokenKind::RParen);
    EXPECT_TRUE(tz.errors().empty());
  }
}

TEST(TokenizerLocale, LeadingDecimalSeparatorStartsANumber) {
  Tokenizer tz(",5+1", LocaleOptions(ExcelLocale::kDeDE));
  const auto& v = tz.tokens();
  ASSERT_GE(v.size(), 2u);
  EXPECT_EQ(v[0].kind, TokenKind::Number);
  EXPECT_DOUBLE_EQ(v[0].number, 0.5);
}

TEST(TokenizerLocale, SecondDecimalSeparatorIsAnInvalidLiteral) {
  Tokenizer tz("1,2,3", LocaleOptions(ExcelLocale::kDeDE));
  (void)tz.tokens();
  ASSERT_FALSE(tz.errors().empty());
  EXPECT_EQ(tz.errors().front().code, LexerErrorCode::InvalidNumberLiteral);
}

TEST(TokenizerLocale, ArrayConstantSeparators) {
  for (const ExcelLocale locale : {ExcelLocale::kDeDE, ExcelLocale::kFrFR}) {
    Tokenizer tz("{1,5.2,5;3,4}", LocaleOptions(locale));
    const auto& v = tz.tokens();
    const std::vector<TokenKind> expected = {TokenKind::LBrace, TokenKind::Number,    TokenKind::Comma,
                                             TokenKind::Number, TokenKind::Semicolon, TokenKind::Number,
                                             TokenKind::RBrace, TokenKind::Eof};
    ASSERT_EQ(v.size(), expected.size());
    for (std::size_t i = 0; i < expected.size(); ++i) {
      EXPECT_EQ(v[i].kind, expected[i]) << i;
    }
    EXPECT_DOUBLE_EQ(v[1].number, 1.5);
    EXPECT_DOUBLE_EQ(v[3].number, 2.5);
    EXPECT_DOUBLE_EQ(v[5].number, 3.4);
    EXPECT_TRUE(tz.errors().empty());
  }
}

TEST(TokenizerLocale, ColumnSeparatorDoesNotJoinNamesInsideBraces) {
  Tokenizer tz("{WAHR.FALSCH}", LocaleOptions(ExcelLocale::kDeDE));
  const auto& v = tz.tokens();
  ASSERT_EQ(v.size(), 6u);
  EXPECT_EQ(v[1].kind, TokenKind::Bool);
  EXPECT_TRUE(v[1].boolean);
  EXPECT_EQ(v[2].kind, TokenKind::Comma);
  EXPECT_EQ(v[3].kind, TokenKind::Bool);
  EXPECT_FALSE(v[3].boolean);
}

TEST(TokenizerLocale, ListSeparatorOutsideBracesIsNotARowSeparator) {
  EXPECT_EQ(KindsOf("A1;B1", LocaleOptions(ExcelLocale::kDeDE)),
            (std::vector<TokenKind>{TokenKind::CellRef, TokenKind::Comma, TokenKind::CellRef, TokenKind::Eof}));
}

TEST(TokenizerLocale, BooleanNames) {
  Tokenizer de("WAHR falsch", LocaleOptions(ExcelLocale::kDeDE));
  const auto& d = de.tokens();
  ASSERT_GE(d.size(), 3u);
  EXPECT_EQ(d[0].kind, TokenKind::Bool);
  EXPECT_TRUE(d[0].boolean);
  EXPECT_EQ(d[2].kind, TokenKind::Bool);
  EXPECT_FALSE(d[2].boolean);

  Tokenizer fr("VRAI FAUX TRUE", LocaleOptions(ExcelLocale::kFrFR));
  const auto& f = fr.tokens();
  ASSERT_GE(f.size(), 5u);
  EXPECT_TRUE(f[0].boolean);
  EXPECT_EQ(f[2].kind, TokenKind::Bool);
  EXPECT_FALSE(f[2].boolean);
  EXPECT_EQ(f[4].kind, TokenKind::Bool);

  // Without the locale the localized spelling is a name.
  EXPECT_EQ(KindsOf("WAHR"), (std::vector<TokenKind>{TokenKind::Ident, TokenKind::Eof}));
}

TEST(TokenizerLocale, LocalizedErrorName) {
  Tokenizer tz("#NV", LocaleOptions(ExcelLocale::kDeDE));
  const auto& v = tz.tokens();
  ASSERT_EQ(v.size(), 2u);
  EXPECT_EQ(v[0].kind, TokenKind::ErrorLiteral);
  EXPECT_EQ(v[0].error_code, ErrorCode::NA);
  // The canonical spelling is still accepted.
  Tokenizer canonical("#N/A", LocaleOptions(ExcelLocale::kDeDE));
  EXPECT_EQ(canonical.tokens()[0].error_code, ErrorCode::NA);
  // Without the locale `#NV` is not an error literal.
  Tokenizer plain("#NV");
  (void)plain.tokens();
  EXPECT_FALSE(plain.errors().empty());
}

TEST(TokenizerLocale, QuotedTextAndStructuredRefsKeepSeparators) {
  for (const ExcelLocale locale : {ExcelLocale::kDeDE, ExcelLocale::kFrFR}) {
    Tokenizer sheet("'a;b'!A1", LocaleOptions(locale));
    const auto& s = sheet.tokens();
    ASSERT_GE(s.size(), 3u);
    EXPECT_EQ(s[0].kind, TokenKind::SheetName);
    EXPECT_EQ(s[0].text, "a;b");

    Tokenizer text("\"x;y\"", LocaleOptions(locale));
    const auto& t = text.tokens();
    ASSERT_EQ(t.size(), 2u);
    EXPECT_EQ(t[0].kind, TokenKind::String);
    EXPECT_EQ(t[0].text, "x;y");

    Tokenizer table("Tbl[[#Headers],[a;b]]", LocaleOptions(locale));
    std::size_t semicolons = 0;
    std::size_t commas = 0;
    for (const Token& token : table.tokens()) {
      semicolons += token.kind == TokenKind::Semicolon ? 1 : 0;
      commas += token.kind == TokenKind::Comma ? 1 : 0;
    }
    EXPECT_EQ(semicolons, 1u);
    EXPECT_EQ(commas, 1u);
  }
}

TEST(TokenizerLocale, InvariantFactsLexLikeTheDefaultPath) {
  const char* const sources[] = {"SUM(1.5,2;3)", "{1,2.5;3,4}", "IF(TRUE,#N/A,FALSE)", "'a,b'!A1+.5",
                                 "T[[#Headers],[a]]"};
  for (const ExcelLocale locale :
       {ExcelLocale::kEnUS, ExcelLocale::kJaJP, ExcelLocale::kZhCN, ExcelLocale::kKoKR, ExcelLocale::kThTH}) {
    for (const char* source : sources) {
      EXPECT_EQ(KindsOf(source, LocaleOptions(locale)), KindsOf(source)) << source;
    }
  }
}

TEST(Tokenizer, TrailingTrimSkipsSpaceBeforeTheOperand) {
  Tokenizer spaced("A1:. A10");
  const auto& tokens = spaced.tokens();
  ASSERT_GE(tokens.size(), 3U);
  EXPECT_EQ(tokens[1].kind, TokenKind::Colon);
  EXPECT_EQ(tokens[1].lexeme, ":.");
  EXPECT_EQ(tokens[1].trim, TrimRefMode::Trailing);
  EXPECT_TRUE(spaced.errors().empty());
  for (const char* text : {"A1:. ", "A1:.("}) {
    Tokenizer t(text);
    const auto& toks = t.tokens();
    ASSERT_GE(toks.size(), 2U) << text;
    EXPECT_EQ(toks[1].kind, TokenKind::Colon) << text;
    EXPECT_EQ(toks[1].trim, TrimRefMode::None) << text;
    ASSERT_FALSE(t.errors().empty()) << text;
    EXPECT_EQ(t.errors().front().code, LexerErrorCode::InvalidCharacter) << text;
    EXPECT_EQ(t.errors().front().range.start, 3U) << text;
  }
}

// Lexemes and kinds of the tokens before the Eof, as `kind:lexeme` pairs.
std::string TokenSummary(std::string_view src) {
  Tokenizer t(src);
  std::string out;
  for (const auto& tok : t.tokens()) {
    if (tok.kind == TokenKind::Eof) {
      break;
    }
    const char* kind = tok.kind == TokenKind::Ident     ? "I"
                       : tok.kind == TokenKind::CellRef ? "R"
                       : tok.kind == TokenKind::Bang    ? "B"
                       : tok.kind == TokenKind::Number  ? "N"
                       : tok.kind == TokenKind::Colon   ? (tok.trim == TrimRefMode::Leading ? "L" : "C")
                                                        : "?";
    out += std::string(kind) + ":" + std::string(tok.lexeme) + " ";
  }
  return out;
}

TEST(Tokenizer, UnformedLeadingDotJoinsTheEndpointAsAName) {
  EXPECT_EQ(TokenSummary("A1.:nmend"), "I:A1. C:: I:nmend ");
  EXPECT_EQ(TokenSummary("A.:nmend"), "I:A. C:: I:nmend ");
  EXPECT_EQ(TokenSummary("A1:B2.:C10"), "R:A1 C:: I:B2. C:: R:C10 ");
  EXPECT_EQ(TokenSummary("Sheet2!A1.:nmend"), "I:Sheet2 B:! I:A1. C:: I:nmend ");
}

TEST(Tokenizer, FormedAndUnjoinableLeadingDotKeepTheOperator) {
  EXPECT_EQ(TokenSummary("A1.:A10"), "R:A1 L:.: R:A10 ");
  EXPECT_EQ(TokenSummary("A1.:B2(").rfind("R:A1 L:.: R:B2 ", 0), 0U);
  EXPECT_EQ(TokenSummary("A1.:LOG10(").rfind("I:A1. C:: ", 0), 0U);
  EXPECT_EQ(TokenSummary("$A$1.:nmend"), "R:$A$1 L:.: I:nmend ");
  EXPECT_EQ(TokenSummary("1.:nmend"), "N:1 L:.: I:nmend ");
}

// In `=SUM(Sheet1:Sheet2!A1.:A10)` the span is no qualifier, so the dot joins `A1.` as a name.
TEST(Tokenizer, UnformedLeadingDotJoinsAfterABareSpan) {
  EXPECT_EQ(TokenSummary("Sheet1:Sheet2!A1.:A10"), "I:Sheet1 C:: I:Sheet2 B:! I:A1. C:: R:A10 ");
  // `=ROWS(Sheet1:Sheet2!A1.:nmend)`.
  EXPECT_EQ(TokenSummary("Sheet1:Sheet2!A1.:nmend"), "I:Sheet1 C:: I:Sheet2 B:! I:A1. C:: I:nmend ");
}

// ---------------------------------------------------------------------------
// Reuse via reset()
// ---------------------------------------------------------------------------

bool ViewInside(std::string_view view, const std::string& buffer) {
  return view.data() >= buffer.data() && view.data() + view.size() <= buffer.data() + buffer.size();
}

// Tokenizes `first`, resets to `second`, and compares the stream and errors
// with a fresh tokenizer over `second`. `first` is overwritten after the
// reset, so a token or error left over from it cannot compare equal.
void ExpectResetMatchesFresh(std::string first, const std::string& second, TokenizerOptions opts = {}) {
  Tokenizer reused(first, opts);
  const std::size_t first_tokens = reused.tokens().size();
  ASSERT_GT(first_tokens, 0u);
  const std::size_t capacity = reused.tokens().capacity();
  reused.reset(second);
  first.assign(first.size(), 'X');

  Tokenizer fresh(second, opts);
  const auto& got = reused.tokens();
  const auto& want = fresh.tokens();
  EXPECT_GE(got.capacity(), capacity);
  ASSERT_EQ(got.size(), want.size()) << second;
  for (std::size_t i = 0; i < want.size(); ++i) {
    SCOPED_TRACE(i);
    EXPECT_EQ(got[i].kind, want[i].kind);
    EXPECT_EQ(got[i].range.start, want[i].range.start);
    EXPECT_EQ(got[i].range.end, want[i].range.end);
    EXPECT_EQ(got[i].range.line, want[i].range.line);
    EXPECT_EQ(got[i].range.column, want[i].range.column);
    EXPECT_EQ(got[i].lexeme, want[i].lexeme);
    EXPECT_TRUE(got[i].lexeme.empty() || ViewInside(got[i].lexeme, second));
    EXPECT_EQ(got[i].number, want[i].number);
    EXPECT_EQ(got[i].is_integer, want[i].is_integer);
    EXPECT_EQ(got[i].boolean, want[i].boolean);
    EXPECT_EQ(got[i].text, want[i].text);
    EXPECT_EQ(got[i].error_code, want[i].error_code);
    EXPECT_EQ(got[i].trim, want[i].trim);
  }
  ASSERT_EQ(reused.errors().size(), fresh.errors().size()) << second;
  for (std::size_t i = 0; i < fresh.errors().size(); ++i) {
    SCOPED_TRACE(i);
    EXPECT_EQ(reused.errors()[i].code, fresh.errors()[i].code);
    EXPECT_EQ(reused.errors()[i].range.start, fresh.errors()[i].range.start);
    EXPECT_EQ(reused.errors()[i].range.end, fresh.errors()[i].range.end);
    EXPECT_EQ(reused.errors()[i].range.line, fresh.errors()[i].range.line);
    EXPECT_EQ(reused.errors()[i].range.column, fresh.errors()[i].range.column);
    EXPECT_EQ(reused.errors()[i].lexeme, fresh.errors()[i].lexeme);
    EXPECT_TRUE(reused.errors()[i].lexeme.empty() || ViewInside(reused.errors()[i].lexeme, second));
  }
}

TEST(TokenizerReset, MatchesAFreshTokenizerAfterAnErroringSource) {
  ExpectResetMatchesFresh("\"ab\"\"c", "SUM(A1:B2)#+\"x\"\"y\"");
  ExpectResetMatchesFresh("{1,2;[x'", "'it''s'!A1+{1,2;3,4}");
  ExpectResetMatchesFresh(
      "A1\n+\x80"
      "B2",
      "#N/A+A1.:.B2");
  ExpectResetMatchesFresh("'unterminated!A1", "Table[[#Headers],['#x]]");
}

TEST(TokenizerReset, MatchesAFreshTokenizerAfterACleanSource) {
  ExpectResetMatchesFresh("A1+B2*3", "\"unterminated");
  ExpectResetMatchesFresh("A1#", "1");
  ExpectResetMatchesFresh("A1+B2", "");
  ExpectResetMatchesFresh("OFFSET(A1,1,0)", "#REF!/2");
}

TEST(TokenizerReset, KeepsTheLocaleOptions) {
  ExpectResetMatchesFresh("1,5;\"", "SUMME(1,5;2)+{1;2\\3}", LocaleOptions(ExcelLocale::kDeDE));
}

TEST(TokenizerStringLiterals, LineBreaksKeepEveryByte) {
  for (const char* text : {"a\r\nb", "a\rb", "a\nb"}) {
    SCOPED_TRACE(text);
    const std::string body(text);
    const std::string source = "\"" + body + "\"";
    Tokenizer tz(source);
    const auto& v = tz.tokens();
    ASSERT_EQ(v.size(), 2u);
    EXPECT_EQ(v[0].kind, TokenKind::String);
    EXPECT_EQ(std::string(v[0].text), body);
    EXPECT_EQ(v[0].range.end, body.size() + 2u);
  }
  Tokenizer tz("'a\r\nb'!A1");
  const auto& v = tz.tokens();
  ASSERT_FALSE(v.empty());
  EXPECT_EQ(v[0].kind, TokenKind::SheetName);
  EXPECT_EQ(std::string(v[0].text), "a\r\nb");
}

TEST(TokenizerExcessiveLength, SurrogatePairNeverStraddlesTheCap) {
  const auto excessive = [](const Tokenizer& tz) {
    for (const LexerError& err : tz.errors()) {
      if (err.code == LexerErrorCode::ExcessiveLength) {
        return true;
      }
    }
    return false;
  };
  TokenizerOptions opts;
  opts.max_formula_length_utf16 = 5;
  {
    Tokenizer tz("\"AAA\"", opts);
    (void)tz.tokens();
    EXPECT_FALSE(excessive(tz));
  }
  {
    Tokenizer tz("\"A\xF0\x9F\x98\x80\"", opts);
    (void)tz.tokens();
    EXPECT_FALSE(excessive(tz));
    EXPECT_EQ(tz.tokens().back().range.end, 5u);
  }
  {
    Tokenizer tz("\"AAAA\"", opts);
    (void)tz.tokens();
    EXPECT_TRUE(excessive(tz));
    EXPECT_EQ(tz.tokens().back().range.end, 5u);
  }
  {
    Tokenizer tz("\"AAA\xF0\x9F\x98\x80\"", opts);
    (void)tz.tokens();
    EXPECT_TRUE(excessive(tz));
    EXPECT_EQ(tz.tokens().back().range.end, 4u);
  }
  {
    Tokenizer tz("\"AAA\xF0\x9F\x98\x80", opts);
    (void)tz.tokens();
    EXPECT_TRUE(excessive(tz));
    EXPECT_EQ(tz.tokens().back().range.end, 4u);
  }
  {
    const std::string source = std::string(8191, 'a') + "\xF0\x9F\x98\x80";
    Tokenizer tz(source);
    (void)tz.tokens();
    EXPECT_TRUE(excessive(tz));
    EXPECT_EQ(tz.tokens().back().range.end, 8191u);
  }
  {
    const std::string source = std::string(8190, 'a') + "\xF0\x9F\x98\x80";
    Tokenizer tz(source);
    (void)tz.tokens();
    EXPECT_FALSE(excessive(tz));
  }
}

TEST(TokenizerLocale, LocalizedLiteralsFoldCase) {
  const TokenizerOptions opts = LocaleOptions(ExcelLocale::kRuRU);
  Tokenizer truth("\xD0\xB8\xD1\x81\xD1\x82\xD0\xB8\xD0\xBD\xD0\xB0", opts);  // истина
  EXPECT_EQ(truth.tokens()[0].kind, TokenKind::Bool);
  EXPECT_TRUE(truth.tokens()[0].boolean);
  Tokenizer error("#\xD1\x81\xD1\x81\xD1\x8B\xD0\xBB\xD0\xBA\xD0\xB0!", opts);  // #ссылка!
  EXPECT_EQ(error.tokens()[0].kind, TokenKind::ErrorLiteral);
  EXPECT_EQ(error.tokens()[0].error_code, ErrorCode::Ref);
}

}  // namespace
}  // namespace parser
}  // namespace formulon
