//
// Astral characters in number-format codes: the forms Excel saves (a backslash before each UTF-16 unit) join into
// one escaped character in the model and split back on write.

#include "io/num_fmt_astral.h"

#include <string>

#include "gtest/gtest.h"

namespace formulon::io {
namespace {

// U+1F600 and its units in the 3-byte form a reader yields for a lone surrogate.
const std::string kGrin = "\xF0\x9F\x98\x80";
const std::string kHi = "\xED\xA0\xBD";  // U+D83D
const std::string kLo = "\xED\xB8\x80";  // U+DE00

TEST(NumFmtAstral, XlsxSurrogateEscapesDecodeAndOthersStay) {
  EXPECT_EQ(decode_format_code_surrogates("0\\_xd83d_\\_xde00_"), "0\\" + kHi + "\\" + kLo);
  EXPECT_EQ(decode_format_code_surrogates("0\\_xD83D_\\_xDE00_"), "0\\" + kHi + "\\" + kLo);
  EXPECT_EQ(decode_format_code_surrogates("0_x0041_"), "0_x0041_");
  EXPECT_EQ(decode_format_code_surrogates("0_x005F_xd83d_"), "0_x005F_xd83d_");
  EXPECT_EQ(decode_format_code_surrogates("0_x005F_x0041_"), "0_x005F_x0041_");
  EXPECT_EQ(decode_format_code_surrogates("0_xd83d"), "0_xd83d");
  EXPECT_EQ(decode_format_code_surrogates("0_Xd83d_"), "0_Xd83d_");
}

TEST(NumFmtAstral, EscapedPairJoinsIntoOneCharacter) {
  EXPECT_EQ(join_escaped_astrals("0\\" + kHi + "\\" + kLo), "0\\" + kGrin);
  EXPECT_EQ(join_escaped_astrals("0\\" + kHi + kLo), "0\\" + kHi + kLo);
  EXPECT_EQ(join_escaped_astrals("0\\" + kLo + "\\" + kHi), "0\\" + kLo + "\\" + kHi);
  EXPECT_EQ(join_escaped_astrals("0\\" + kHi), "0\\" + kHi);
  EXPECT_EQ(join_escaped_astrals("0" + kGrin), "0" + kGrin);
}

TEST(NumFmtAstral, SplitIsTheInverseOfJoin) {
  EXPECT_EQ(split_escaped_astrals("0\\" + kGrin), "0\\" + kHi + "\\" + kLo);
  EXPECT_EQ(split_escaped_astrals("0" + kGrin), "0" + kGrin);
  EXPECT_EQ(split_escaped_astrals("0\\\\" + kGrin), "0\\\\" + kGrin);
  EXPECT_EQ(split_escaped_astrals("0\"\\" + kGrin + "\""), "0\"\\" + kGrin + "\"");
  EXPECT_EQ(join_escaped_astrals("0\\\\" + kHi + "\\" + kLo), "0\\\\" + kHi + "\\" + kLo);
}

TEST(NumFmtAstral, XlsxTextWritesEachUnitAsAnEscape) {
  EXPECT_EQ(xlsx_format_code_text("0\\" + kGrin), "0\\_xd83d_\\_xde00_");
  EXPECT_EQ(xlsx_format_code_text("0\\" + kHi), "0\\_xd83d_");
  EXPECT_EQ(xlsx_format_code_text("0_x005F_x0041_"), "0_x005F_x0041_");
  EXPECT_EQ(xlsx_format_code_text("0" + kGrin), "0" + kGrin);
}

}  // namespace
}  // namespace formulon::io
