//
// Unit tests for the `*` / `?` / `~` wildcard matchers declared in
// `wildcard.h`: codepoint-aware matching and the SEARCHB byte-mode `?`.

#include "eval/wildcard.h"

#include <cstddef>
#include <string>
#include <string_view>

#include "eval/collated_wildcard.h"
#include "excel_profile.h"
#include "gtest/gtest.h"

namespace formulon {
namespace eval {
namespace {

// ---------------------------------------------------------------------------
// wildcard_match: codepoint-aware `*` backtracking and `?` matching.
// ---------------------------------------------------------------------------

TEST(WildcardMatchCodepoint, StarBacktrackAdvancesWholeCodepoints) {
  // Regression: `*` backtracking used to advance one BYTE, letting a
  // following `?` match a UTF-8 continuation byte and spuriously match.
  // `*??c*` against "あcう" must NOT match (only 3 codepoints: あ, c, う —
  // there is no "c" two codepoints in from any start after consuming two).
  EXPECT_FALSE(wildcard_match("*??c*",
                              "\xE3\x81\x82"
                              "c"
                              "\xE3\x81\x86"));
}

TEST(WildcardMatchCodepoint, QuestionMatchesExactlyOneCodepoint) {
  // "?" matches a single multibyte codepoint.
  EXPECT_TRUE(wildcard_match("?", "\xE3\x81\x82"));  // あ
  EXPECT_FALSE(wildcard_match("?",
                              "\xE3\x81\x82"
                              "\xE3\x81\x84"));        // あい (2 cp)
  EXPECT_FALSE(wildcard_match("??", "\xE3\x81\x82"));  // one cp cannot fill two ?
}

TEST(WildcardMatchCodepoint, SupplementaryCharacterTakesTwoQuestionMarks) {
  // A 4-byte codepoint (U+1F600) is two UTF-16 units, so one "?" matches half of it.
  EXPECT_FALSE(wildcard_match("?", "\xF0\x9F\x98\x80"));
  EXPECT_TRUE(wildcard_match("??", "\xF0\x9F\x98\x80"));
  EXPECT_FALSE(wildcard_match("a?b",
                              "a"
                              "\xF0\x9F\x98\x80"
                              "b"));
  EXPECT_TRUE(wildcard_match("a??b",
                             "a"
                             "\xF0\x9F\x98\x80"
                             "b"));
  // A literal never matches half of a character, but a star can stop inside one.
  EXPECT_TRUE(wildcard_match("*?b",
                             "a"
                             "\xF0\x9F\x98\x80"
                             "b"));
  EXPECT_FALSE(wildcard_match("a?\xF0\x9F\x98\x80", "a\xF0\x9F\x98\x80"));
  EXPECT_TRUE(wildcard_match("a*b",
                             "a"
                             "\xF0\x9F\x98\x80"
                             "b"));
}

// A part that has no place after a `*` has none from any later start either, so one pass over the text decides.
TEST(CollatedWildcardFind, AFailedStarIsNotRetriedFromEveryStart) {
  const ExcelProfile profile{};
  const std::string text(32767U, 'a');
  EXPECT_EQ(collated_wildcard_find("*" + std::string(1000U, 'a') + "b", text, 0U, profile, DbcsCodepage::kNone),
            std::string_view::npos);
  EXPECT_EQ(collated_wildcard_find("b*a", "aab-a", 0U, profile, DbcsCodepage::kNone), 2U);
  EXPECT_EQ(collated_wildcard_find("a*c", "ab ac", 0U, profile, DbcsCodepage::kNone), 0U);
  EXPECT_EQ(collated_wildcard_find("ab*c", "axab", 0U, profile, DbcsCodepage::kNone), std::string_view::npos);
}

TEST(WildcardMatchCodepoint, LoneSurrogateIsOneQuestionMark) {
  // A lone surrogate in its 3-byte form is one UTF-16 unit, in both matchers.
  const ExcelProfile profile = mac_365_ja_jp_profile();
  for (const std::string_view text : {std::string_view("\xED\xA0\xBD"), std::string_view("\xED\xB8\x80")}) {
    EXPECT_TRUE(wildcard_match("?", text));
    EXPECT_FALSE(wildcard_match("??", text));
    EXPECT_TRUE(collated_wildcard_match("?", text, profile));
    EXPECT_FALSE(collated_wildcard_match("??", text, profile));
  }
  EXPECT_TRUE(wildcard_match("?a",
                             "\xED\xA0\xBD"
                             "a"));
  EXPECT_TRUE(collated_wildcard_match("?a",
                                      "\xED\xA0\xBD"
                                      "a",
                                      profile));
  EXPECT_TRUE(collated_wildcard_match("??", "\xF0\x9F\x98\x80", profile));
}

TEST(WildcardMatchCodepoint, MalformedLeadByteIsOneUnit) {
  // A lead byte without its continuation is one unit; the next byte stays its own.
  EXPECT_TRUE(wildcard_match("?A",
                             "\xC3"
                             "A"));
  EXPECT_TRUE(wildcard_match("??", "\xE3\x81"));
  EXPECT_FALSE(wildcard_match("?", "\xE3\x81"));
}

TEST(WildcardMatchCodepoint, StarSwallowsMultibyteRun) {
  // `*` skips a run of multibyte codepoints and the trailing literal aligns.
  EXPECT_TRUE(wildcard_match("*c",
                             "\xE3\x81\x82"
                             "\xE3\x81\x84"
                             "c"));  // あいc
  EXPECT_TRUE(wildcard_match("*?c",
                             "\xE3\x81\x82"
                             "c"));  // あc
}

}  // namespace
}  // namespace eval
}  // namespace formulon
