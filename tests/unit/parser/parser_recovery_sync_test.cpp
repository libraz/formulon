//
// Recovery tests for the Pratt parser: after a diagnostic the parser must resume at the next sync point, so one
// defect yields one error and later siblings still parse.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <vector>

#include "gtest/gtest.h"
#include "parser/ast.h"
#include "parser/parse_error.h"
#include "parser/parser.h"
#include "utils/arena.h"

namespace formulon {
namespace parser {
namespace {

bool HasErrorCode(const std::vector<ParseError>& errors, ParseErrorCode code) {
  return std::any_of(errors.begin(), errors.end(), [code](const ParseError& e) { return e.code == code; });
}

std::size_t CountErrorCode(const std::vector<ParseError>& errors, ParseErrorCode code) {
  return static_cast<std::size_t>(
      std::count_if(errors.begin(), errors.end(), [code](const ParseError& e) { return e.code == code; }));
}

std::vector<ParseErrorCode> ErrorCodes(const std::vector<ParseError>& errors) {
  std::vector<ParseErrorCode> codes;
  for (const ParseError& e : errors) {
    codes.push_back(e.code);
  }
  return codes;
}

// Parses `src` and returns the error codes in order.
std::vector<ParseErrorCode> CodesFor(const std::string& src) {
  Arena a;
  Parser p(src, a);
  p.parse();
  return ErrorCodes(p.errors());
}

TEST(ParserRecoverySync, JaggedArrayInCallReportsOnlyTheRowMismatch) {
  Arena a;
  Parser p("=SUM({1,2;3;4,5})", a);
  AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  EXPECT_EQ(root->kind(), NodeKind::Call);
  ASSERT_EQ(p.errors().size(), 1U);
  EXPECT_EQ(p.errors()[0].code, ParseErrorCode::ArrayRowMismatch);
}

TEST(ParserRecoverySync, JaggedArrayAtTopLevelReportsOnlyTheRowMismatch) {
  Arena a;
  Parser p("={1,2;3;4,5}", a);
  p.parse();
  ASSERT_EQ(p.errors().size(), 1U);
  EXPECT_EQ(p.errors()[0].code, ParseErrorCode::ArrayRowMismatch);
}

TEST(ParserRecoverySync, UnquotedQualifierFailureMatchesQuotedAtTopLevel) {
  EXPECT_EQ(CodesFor("=Sheet1!+1"), CodesFor("='Sheet 1'!+1"));
  const std::vector<ParseErrorCode> unquoted = CodesFor("=Sheet1!*");
  EXPECT_EQ(unquoted, CodesFor("='Sheet 1'!*"));
  ASSERT_EQ(unquoted.size(), 1U);
  EXPECT_EQ(unquoted[0], ParseErrorCode::InvalidReference);
}

TEST(ParserRecoverySync, UnquotedQualifierFailureMatchesQuotedInCallArgument) {
  EXPECT_EQ(CodesFor("=SUM(Sheet1!%,2)"), CodesFor("=SUM('Sheet 1'!%,2)"));
  const std::vector<ParseErrorCode> unquoted = CodesFor("=SUM(Sheet1!*,2)");
  EXPECT_EQ(unquoted, CodesFor("=SUM('Sheet 1'!*,2)"));
  ASSERT_EQ(unquoted.size(), 1U);
  EXPECT_EQ(unquoted[0], ParseErrorCode::InvalidReference);
}

TEST(ParserRecoverySync, JaggedArrayMissingCloseBraceInCallAlsoReportsTheCall) {
  // With no `}` the skip runs to the end, so the enclosing call reports its own missing `)`.
  const std::vector<ParseErrorCode> expected = {ParseErrorCode::ArrayRowMismatch, ParseErrorCode::ExpectedCloseParen};
  EXPECT_EQ(CodesFor("=SUM({1,2;3;4,5)"), expected);
}

TEST(ParserRecoverySync, UnbalancedTableBracketReportsOnlyTheBracket) {
  Arena a;
  Parser p("=Table[Col", a);
  EXPECT_NE(p.parse(), nullptr);
  ASSERT_EQ(p.errors().size(), 1U);
  EXPECT_EQ(p.errors()[0].code, ParseErrorCode::UnbalancedBrackets);
}

TEST(ParserRecoverySync, UnbalancedTableBracketInCallArgumentReportsOnlyTheBracket) {
  const std::vector<ParseErrorCode> expected = {ParseErrorCode::UnbalancedBrackets};
  for (const char* src : {"=SUM(Table[Col,2)", "=SUM(1,Table[Col)"}) {
    Arena a;
    Parser p(src, a);
    AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << src;
    EXPECT_EQ(root->kind(), NodeKind::Call) << src;
    EXPECT_EQ(ErrorCodes(p.errors()), expected) << src;
  }
}

TEST(ParserRecoverySync, UnbalancedTableBracketAroundABalancedRunCascades) {
  // Known cascade: the resync after the open `[` stops at the comma behind the balanced `[#Headers]`, so `[Col` is
  // read as the next argument. `#Headers` inside the brackets is a specifier, not an error literal.
  const std::vector<ParseErrorCode> expected = {ParseErrorCode::UnbalancedBrackets, ParseErrorCode::UnbalancedBrackets,
                                                ParseErrorCode::ExpectedCloseParen};
  EXPECT_EQ(CodesFor("=SUM(Table[[#Headers],[Col,2)"), expected);
}

TEST(ParserRecoverySync, UnbalancedExternalTableBracketReportsOnce) {
  Arena a;
  Parser p("=[0]!Tbl[Col", a);
  EXPECT_NE(p.parse(), nullptr);
  const std::vector<ParseErrorCode> expected = {ParseErrorCode::UnbalancedBrackets};
  EXPECT_EQ(ErrorCodes(p.errors()), expected);
}

TEST(ParserRecoverySync, UnbalancedExternalTableBracketInCallArgumentReportsOnce) {
  const std::vector<ParseErrorCode> expected = {ParseErrorCode::UnbalancedBrackets};
  for (const char* src : {"=SUM([0]!Tbl[Col,2)", "=SUM(1,[0]!Tbl[Col)"}) {
    Arena a;
    Parser p(src, a);
    AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << src;
    EXPECT_EQ(root->kind(), NodeKind::Call) << src;
    EXPECT_EQ(ErrorCodes(p.errors()), expected) << src;
  }
}

TEST(ParserRecoverySync, EmptyQuotedSheetSpanEndIsReportedAtTheQualifier) {
  // The range covers the quoted qualifier in UTF-16 units, and the offending token is that qualifier's source text.
  struct Row {
    const char* src;
    std::uint32_t end;
    const char* token;
  };
  const Row rows[] = {
      {"='Data:'!A1", 8U, "'Data:'"},
      {"=':Data'!A1", 8U, "':Data'"},
      {"='\xF0\x9F\x98\x80"
       "Data:'!A1",
       10U,
       "'\xF0\x9F\x98\x80"
       "Data:'"},
  };
  for (const Row& row : rows) {
    Arena a;
    Parser p(row.src, a);
    p.parse();
    const auto it = std::find_if(p.errors().begin(), p.errors().end(),
                                 [](const ParseError& e) { return e.code == ParseErrorCode::InvalidReference; });
    ASSERT_NE(it, p.errors().end()) << row.src;
    EXPECT_EQ(it->range.start, 1U) << row.src;
    EXPECT_EQ(it->range.end, row.end) << row.src;
    EXPECT_EQ(it->offending_token, row.token) << row.src;
  }
}

TEST(ParserRecoverySync, LetCellShapedNameWithOmittedInitialiserIsNotAnExpressionError) {
  Arena a;
  Parser p("=LET(A1,,1)", a);
  p.parse();
  EXPECT_TRUE(HasErrorCode(p.errors(), ParseErrorCode::LetInvalidName));
  EXPECT_FALSE(HasErrorCode(p.errors(), ParseErrorCode::ExpectedExpression));
}

TEST(ParserRecoverySync, LetMissingBodyRecordsArityOnce) {
  for (const char* src : {"=LET(x,1,y,2)", "=LET(x,1)", "=LET(1,2)", "=LET(1,2,3)"}) {
    Arena a;
    Parser p(src, a);
    p.parse();
    EXPECT_EQ(CountErrorCode(p.errors(), ParseErrorCode::LetWrongArity), 1U) << src;
  }
}

TEST(ParserRecoverySync, AStrayTokenSkippedToTheEndAlsoReportsTheCall) {
  // The skip past the stray `2` runs to the end, so the call reports its own missing `)`, as `=SUM(1` does.
  const std::vector<ParseErrorCode> expected = {ParseErrorCode::ExpectedComma, ParseErrorCode::ExpectedCloseParen};
  EXPECT_EQ(CodesFor("=SUM(1 2"), expected);
  EXPECT_EQ(CodesFor("=LAMBDA(x,x)(1 2"), expected);
  EXPECT_EQ(CodesFor("=SUM(1"), std::vector<ParseErrorCode>{ParseErrorCode::ExpectedCloseParen});
}

TEST(ParserRecoverySync, AStrayTokenAfterALetOrLambdaArgumentRecoversAsInACall) {
  const std::vector<ParseErrorCode> expected = {ParseErrorCode::ExpectedComma};
  for (const char* src :
       {"=SUM(ABS(1\"a\"),2)", "=SUM(LET(x,1,x\"a\"),2)", "=SUM(LET(x,1\"a\",x),2)", "=SUM(LAMBDA(x,x\"a\")(1),2)"}) {
    Arena a;
    Parser p(src, a);
    const AstNode* root = p.parse();
    EXPECT_EQ(ErrorCodes(p.errors()), expected) << src;
    ASSERT_NE(root, nullptr) << src;
    ASSERT_EQ(root->kind(), NodeKind::Call) << src;
    EXPECT_EQ(root->as_call_arity(), 2U) << src;
  }
}

TEST(ParserRecoverySync, ALetWhoseOnlyBindingIsCellShapedReportsOnlyTheName) {
  EXPECT_EQ(CodesFor("=LET(A1,1,A1)"), std::vector<ParseErrorCode>{ParseErrorCode::LetInvalidName});
  EXPECT_EQ(CodesFor("=LAMBDA(A1,A1)"), std::vector<ParseErrorCode>{ParseErrorCode::LambdaInvalidParam});
  // Two arguments are still a wrong arity.
  const std::vector<ParseErrorCode> two = {ParseErrorCode::LetInvalidName, ParseErrorCode::LetWrongArity};
  EXPECT_EQ(CodesFor("=LET(A1,1)"), two);
}

}  // namespace
}  // namespace parser
}  // namespace formulon
