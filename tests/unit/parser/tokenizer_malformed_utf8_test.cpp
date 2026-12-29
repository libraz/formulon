// A malformed UTF-8 byte counts as one UTF-16 unit in token positions.

#include <string_view>

#include "gtest/gtest.h"
#include "parser/lexer_error.h"
#include "parser/token.h"
#include "parser/tokenizer.h"

namespace formulon {
namespace parser {
namespace {

TEST(TokenizerMalformedUtf8, MalformedByteAdvancesOneUtf16Unit) {
  Tokenizer tz(
      "A1+\xFF"
      "+B2");
  const auto& v = tz.tokens();
  ASSERT_EQ(v.size(), 5u);
  EXPECT_EQ(v[2].kind, TokenKind::Plus);
  EXPECT_EQ(v[2].range.start, 4u);
  EXPECT_EQ(v[3].kind, TokenKind::CellRef);
  EXPECT_EQ(v[3].range.start, 5u);
  EXPECT_EQ(v[3].range.end, 7u);
}

// A malformed byte ends a bare sheet qualifier as it ends an identifier, so it
// is reported instead of becoming part of a sheet name.
TEST(TokenizerMalformedUtf8, MalformedByteIsNotPartOfABareSheetQualifier) {
  for (const char* text : {"S\x80!A1", "\xC3!A1", "S\xC3!A1"}) {
    Tokenizer tz(text);
    tz.tokens();
    bool invalid = false;
    for (const LexerError& e : tz.errors()) {
      invalid = invalid || e.code == LexerErrorCode::InvalidCharacter;
    }
    EXPECT_TRUE(invalid) << "input byte length " << std::string_view(text).size();
  }
}

TEST(TokenizerMalformedUtf8, WellFormedNonAsciiSheetQualifierStaysOneIdent) {
  Tokenizer tz("\xE8\xA1\xA8!A1");
  ASSERT_FALSE(tz.tokens().empty());
  EXPECT_TRUE(tz.errors().empty());
  EXPECT_EQ(tz.tokens().front().kind, TokenKind::Ident);
  EXPECT_EQ(tz.tokens().front().lexeme, "\xE8\xA1\xA8");
}

}  // namespace
}  // namespace parser
}  // namespace formulon
