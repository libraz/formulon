// Number-format codes Excel refuses when typed into a cell, through every setter that registers one.

#include <cstdint>
#include <string>

#include "formulon_c_styles_test_helpers.h"

namespace {

enum Verdict { kTake, kRefuse, kUnmeasured };

struct EntryRow {
  const char* code;
  Verdict ja_jp;
  Verdict en_us;
};

// Mac Excel 365 ja-JP and en-US, the code set through Range.NumberFormat.
constexpr EntryRow kEntryRows[] = {
    {"0d", kRefuse, kRefuse},
    {"d0", kRefuse, kRefuse},
    {"0 d", kRefuse, kRefuse},
    {"#d", kRefuse, kRefuse},
    {"?d", kRefuse, kRefuse},
    {"0.0d", kRefuse, kRefuse},
    {"00d", kRefuse, kRefuse},
    {"d00", kRefuse, kRefuse},
    {"dd0", kRefuse, kRefuse},
    {"0dd", kRefuse, kRefuse},
    {"0m", kRefuse, kRefuse},
    {"m0", kRefuse, kRefuse},
    {"0s", kRefuse, kRefuse},
    {"s0", kRefuse, kRefuse},
    {"0y", kRefuse, kRefuse},
    {"y0", kRefuse, kRefuse},
    {"0h", kRefuse, kRefuse},
    {"h0", kRefuse, kRefuse},
    {"yyyy0", kRefuse, kRefuse},
    {"0yyyy", kRefuse, kRefuse},
    {"0 yyyy", kRefuse, kRefuse},
    {"yyyy 0", kRefuse, kRefuse},
    {"[h]0", kRefuse, kRefuse},
    {"0.0s", kRefuse, kRefuse},
    {"s.0", kTake, kTake},
    {"ss.00", kTake, kTake},
    {"mm:ss.0", kTake, kTake},
    {"0:00", kRefuse, kRefuse},
    {"0/d", kRefuse, kRefuse},
    {"d/0", kRefuse, kRefuse},
    {"#,##0 d", kRefuse, kRefuse},
    {"0%d", kRefuse, kRefuse},
    {"d0%", kRefuse, kRefuse},
    {"[Red]d0", kRefuse, kRefuse},
    {"0_d", kTake, kTake},
    {"0*d", kTake, kTake},
    {"0\"d\"", kTake, kTake},
    {"0\\d", kTake, kTake},
    {"0 \"x\" d", kRefuse, kRefuse},
    {"d%", kRefuse, kRefuse},
    {"m1d", kRefuse, kRefuse},
    {"0E", kRefuse, kRefuse},
    {"0E+", kRefuse, kRefuse},
    {"0E+0", kTake, kTake},
    {"0E-0", kTake, kTake},
    {"0e+0", kTake, kRefuse},
    {"0e-0", kTake, kRefuse},
    {"0E0", kRefuse, kRefuse},
    {"E+00", kRefuse, kRefuse},
    {"0E+00d", kRefuse, kRefuse},
    {"0.0E+00", kTake, kTake},
    {"e", kTake, kTake},
    {"0e", kRefuse, kRefuse},
    {"0G", kRefuse, kRefuse},
    {"General0", kRefuse, kRefuse},
    {"0General", kRefuse, kRefuse},
    {"General 0", kRefuse, kRefuse},
    {"0N", kRefuse, kRefuse},
    {"0B", kRefuse, kRefuse},
    {"B1yyyy", kTake, kTake},
    {"B2yyyy", kTake, kTake},
    {"B1d", kTake, kTake},
    {"0R", kRefuse, kTake},
    {"ge", kTake, kTake},
    {"0g", kRefuse, kRefuse},
    {"ggge", kTake, kTake},
    {"[$-411]ggge", kTake, kTake},
    {"AM/PM", kTake, kTake},
    {"0AM/PM", kTake, kTake},
    {"0A/P", kTake, kTake},
    {"h AM/PM", kTake, kTake},
    {"aaa", kTake, kTake},
    {"0aaa", kRefuse, kRefuse},
    {"0ddd", kRefuse, kRefuse},
    {"d;0", kTake, kTake},
    {"0;d", kTake, kTake},
    {"0;;d", kTake, kTake},
    {"0;0;0;d", kRefuse, kRefuse},
    {"@d", kRefuse, kRefuse},
    {"d@", kRefuse, kRefuse},
    {"0@", kRefuse, kRefuse},
    {"@0", kRefuse, kRefuse},
    {"0;\"x\"@", kTake, kTake},
    {"yyyy", kTake, kTake},
    {"d", kTake, kTake},
    {"0.00", kTake, kTake},
    {"#,##0", kTake, kTake},
    {"h:mm", kTake, kTake},
    {"0a", kTake, kTake},
    {"d\xEF\xBC\x85", kRefuse, kRefuse},
    {"m\xEF\xBC\x91"
     "d",
     kRefuse, kTake},
    {"yyyy\xE3\x80\x81m", kTake, kTake},
    {".d", kRefuse, kRefuse},
    {".h:mm", kRefuse, kRefuse},
    {"d.", kTake, kTake},
    {"yyyy.m", kTake, kTake},
    {",d", kTake, kTake},
    {":d", kTake, kTake},
    {"0;0;0;0", kRefuse, kRefuse},
    {"0;0;0;#", kRefuse, kRefuse},
    {"0;0;0;%", kRefuse, kRefuse},
    {"0;0;0;0E+0", kRefuse, kRefuse},
    {"0;0;0;General", kTake, kTake},
    {"0;0;0;\"x\"@", kTake, kTake},
    {"General d", kTake, kTake},
    {"d General", kTake, kTake},
    {"dGeneral", kTake, kTake},
    {"General@", kRefuse, kRefuse},
    {"General%", kTake, kTake},
    {"General.d", kRefuse, kRefuse},
    {"Generald", kTake, kTake},
    {"0;0;0;.", kRefuse, kRefuse},
    {"0;0;0;,", kTake, kTake},
    {"0;0;0;/", kRefuse, kRefuse},
    {"0!d", kRefuse, kRefuse},
    {"0!0", kTake, kTake},
    {"!d", kTake, kTake},
    {"d!", kTake, kTake},
    {"0\\!d", kRefuse, kRefuse},
};

struct JaCharRow {
  const char* code;
  bool taken;
};

// Mac Excel 365 ja-JP, `0` followed by one ASCII character.
constexpr JaCharRow kJaCharRows[] = {
    {"0\"", false}, {"0*", false}, {"0/", false}, {"0@", false}, {"0[", false}, {"0\\", false}, {"0_", false},
    {"0B", false},  {"0D", false}, {"0E", false}, {"0G", false}, {"0H", false}, {"0M", false},  {"0N", false},
    {"0R", false},  {"0S", false}, {"0Y", false}, {"0b", false}, {"0d", false}, {"0e", false},  {"0g", false},
    {"0h", false},  {"0m", false}, {"0n", false}, {"0r", false}, {"0s", false}, {"0y", false},  {"0#", true},
    {"0,", true},   {"0.", true},  {"0;", true},  {"0?", true},  {"0 ", true},  {"0!", true},   {"0&", true},
    {"0'", true},   {"0(", true},  {"0)", true},  {"0+", true},  {"0-", true},  {"0:", true},   {"0<", true},
    {"0=", true},   {"0>", true},  {"0]", true},  {"0^", true},  {"0`", true},  {"0{", true},   {"0|", true},
    {"0}", true},   {"0~", true},  {"01", true},  {"02", true},  {"03", true},  {"04", true},   {"05", true},
    {"06", true},   {"07", true},  {"08", true},  {"09", true},  {"0a", true},  {"0c", true},   {"0f", true},
    {"0i", true},   {"0j", true},  {"0k", true},  {"0l", true},  {"0o", true},  {"0q", true},   {"0t", true},
    {"0u", true},   {"0v", true},  {"0w", true},  {"0x", true},  {"0z", true},  {"0A", true},   {"0C", true},
    {"0F", true},   {"0I", true},  {"0J", true},  {"0K", true},  {"0L", true},  {"0O", true},   {"0Q", true},
    {"0T", true},   {"0U", true},  {"0V", true},  {"0W", true},  {"0X", true},  {"0Z", true},
};

// The status `fm_workbook_add_number_format` returns for `code` in a fresh book of `profile`.
fm_status_t AddIn(const char* profile, const char* code) {
  WorkbookGuard wb;
  EXPECT_EQ(fm_workbook_create_for_profile(profile, &wb.handle), 0);
  uint32_t id = 0;
  return fm_workbook_add_number_format(wb.handle, code, &id);
}

void ExpectVerdict(const char* profile, const char* code, Verdict verdict) {
  if (verdict == kUnmeasured) {
    return;
  }
  const fm_status_t want = verdict == kTake ? 0 : FM_STATUS_INVALID_ARGUMENT;
  EXPECT_EQ(AddIn(profile, code), want) << profile << " " << code;
}

}  // namespace

TEST(FormulonCApiNumFmtEntry, CodesFollowExcelsEntryGrammar) {
  for (const EntryRow& row : kEntryRows) {
    ExpectVerdict("mac-365-ja_JP", row.code, row.ja_jp);
    ExpectVerdict("mac-365-en_US", row.code, row.en_us);
  }
}

// A lower-case exponent is taken where `r` is a date letter: Mac Excel 365 zh-TW takes it, zh-CN and ko-KR refuse it.
TEST(FormulonCApiNumFmtEntry, LowerCaseExponentFollowsTheLocale) {
  for (const char* code : {"0e+0", "0e-0", "0.0e+00", "#e+#"}) {
    ExpectVerdict("mac-365-zh_TW", code, kTake);
    ExpectVerdict("mac-365-zh_CN", code, kRefuse);
    ExpectVerdict("mac-365-ko_KR", code, kRefuse);
  }
}

// Mac Excel 365 keeps the cell's format when it is set to an elapsed unit beside an AM/PM or A/P marker.
TEST(FormulonCApiNumFmtEntry, AnElapsedUnitBesideAMarkerIsRefused) {
  for (const char* profile : {"mac-365-ja_JP", "mac-365-en_US", "mac-365-es_ES"}) {
    for (const char* code : {"[h]:mm AM/PM", "[h]:mm:ss AM/PM", "[m]:ss AM/PM", "[s] AM/PM", "[h]:mm A/P"}) {
      ExpectVerdict(profile, code, kRefuse);
    }
    ExpectVerdict(profile, "[h]:mm", kTake);
    ExpectVerdict(profile, "h:mm AM/PM", kTake);
  }
}

// it-IT's `x`, a date letter TEXT renders as nothing, is text at entry: Mac Excel 365 it-IT takes `0X` and `0x`.
TEST(FormulonCApiNumFmtEntry, ItalianBlankDateLetterIsTextAtEntry) {
  for (const char* code : {"0X", "0x"}) {
    ExpectVerdict("mac-365-it_IT", code, kTake);
  }
}

TEST(FormulonCApiNumFmtEntry, JaZeroAndOneAsciiCharacter) {
  for (const JaCharRow& row : kJaCharRows) {
    ExpectVerdict("mac-365-ja_JP", row.code, row.taken ? kTake : kRefuse);
  }
}

// A bare glyph entry reads as ASCII is judged as that character, per Mac Excel 365 entry rows of `0` plus the glyph.
TEST(FormulonCApiNumFmtEntry, GlyphsEntryReadsAsAscii) {
  for (const char* profile : {"mac-365-ja_JP", "mac-365-en_US"}) {
    for (const char* code : {"0＂", "0＊", "0／", "0＠", "0［", "0＼", "0＿", "0Ｄ", "0ｅ", "0ℋ", "0ⅆ", "0è", "0Ð",
                             "0ħ", "0ſ", "0“", "0〝"}) {
      ExpectVerdict(profile, code, kRefuse);
    }
    for (const char* code : {"0Ａ", "0ａ"}) {
      ExpectVerdict(profile, code, kTake);
    }
  }
  for (const char* profile : {"mac-365-ja_JP", "mac-365-en_US", "mac-365-de_DE", "mac-365-fr_FR", "mac-365-th_TH",
                              "mac-365-zh_CN", "mac-365-ko_KR"}) {
    ExpectVerdict(profile, "0é", kRefuse);
  }
  for (const char* code : {"0À", "0ß", "0Æ", "0Ç"}) {
    ExpectVerdict("mac-365-ja_JP", code, kTake);
  }
  ExpectVerdict("mac-365-ru_RU", "0Д", kTake);
}

// Each glyph class reads as ASCII in every locale.
TEST(FormulonCApiNumFmtEntry, GlyphsReadAsAsciiInEveryLocale) {
  for (const char* profile :
       {"mac-365-de_DE", "mac-365-fr_FR", "mac-365-zh_CN", "mac-365-ko_KR", "mac-365-th_TH", "mac-365-ru_RU",
        "mac-365-zh_TW", "mac-365-it_IT", "mac-365-nl_NL", "mac-365-es_ES", "mac-365-es_MX", "mac-365-pt_BR"}) {
    for (const char* code : {"0Ð", "0Ñ", "0è", "0„", "0ℋ", "0ⅆ", "0〞", "0／", "0＠", "0Ｄ", "0ｙ"}) {
      ExpectVerdict(profile, code, kRefuse);
    }
  }
  for (const char* profile : {"mac-365-ja_JP", "mac-365-en_US"}) {
    for (const char* code : {"0ป", "0ว", "0ด", "0ช", "0น", "0ท"}) {
      ExpectVerdict(profile, code, kRefuse);
    }
  }
}

// `R` letterforms follow the locale's `R`, and `￥` is the backslash only under ja-JP.
TEST(FormulonCApiNumFmtEntry, GlyphVerdictsFollowTheLocale) {
  for (const char* profile : {"mac-365-ja_JP", "mac-365-zh_TW"}) {
    ExpectVerdict(profile, "0Ŕ", kRefuse);
  }
  for (const char* profile : {"mac-365-de_DE", "mac-365-zh_CN", "mac-365-ko_KR"}) {
    ExpectVerdict(profile, "0Ŕ", kTake);
  }
  ExpectVerdict("mac-365-ja_JP", "0ℜ", kRefuse);
  ExpectVerdict("mac-365-en_US", "0ℜ", kTake);
  ExpectVerdict("mac-365-ja_JP", "0￥", kRefuse);
  for (const char* profile : {"mac-365-en_US", "mac-365-zh_TW", "mac-365-zh_CN", "mac-365-ko_KR"}) {
    ExpectVerdict(profile, "0￥", kTake);
  }
  for (const char* code : {"0ป", "0ว", "0ด", "0ช", "0น", "0ท"}) {
    ExpectVerdict("mac-365-th_TH", code, kRefuse);
  }
}

// An escaped or quoted glyph is text, as an escaped or quoted ASCII letter is.
TEST(FormulonCApiNumFmtEntry, EscapedOrQuotedGlyphIsText) {
  for (const char* code : {"0\\é", "0\"é\"", "0\\Ｄ", "0\"“\""}) {
    ExpectVerdict("mac-365-en_US", code, kTake);
    ExpectVerdict("mac-365-ja_JP", code, kTake);
  }
}

// The code `fm_workbook_add_number_format` stores for `given` under `profile`, or "" when entry refuses it.
std::string EnteredCode(const char* profile, const char* given) {
  WorkbookGuard wb;
  EXPECT_EQ(fm_workbook_create_for_profile(profile, &wb.handle), 0);
  uint32_t id = 0;
  if (fm_workbook_add_number_format(wb.handle, given, &id) != 0) {
    return "";
  }
  int32_t present = 0;
  const char* code = nullptr;
  EXPECT_EQ(fm_workbook_get_number_format(wb.handle, id, &present, &code), 0);
  return code != nullptr ? code : "";
}

// Each double-quote glyph opens a quote only the same glyph closes; its text is kept and the quote stored with `"`.
TEST(FormulonCApiNumFmtEntry, QuoteGlyphPairIsAQuotedLiteral) {
  for (const char* profile : {"mac-365-ja_JP", "mac-365-en_US"}) {
    for (const char* code : {"0”a”", "0„a„", "0‟a‟", "0〝a〝", "0〞a〞", "0〟a〟"}) {
      EXPECT_EQ(EnteredCode(profile, code), "0\"a\"") << profile << " " << code;
    }
    EXPECT_EQ(EnteredCode(profile, "0〝０〝"), "0\"０\"") << profile;
    EXPECT_EQ(EnteredCode(profile, "0〝[〝"), "0\"[\"") << profile;
    EXPECT_EQ(EnteredCode(profile, "0〝a;b〝"), "0\"a;b\"") << profile;
    EXPECT_EQ(EnteredCode(profile, "0\"“\""), "0\"“\"") << profile;
  }
  EXPECT_EQ(EnteredCode("mac-365-en_US", "0＂a＂"), "0\"a\"");
}

// A glyph quote that another quote mark would close never closes, and a lone glyph is refused as a lone `"` is.
TEST(FormulonCApiNumFmtEntry, UnclosedQuoteGlyphIsRefused) {
  for (const char* profile : {"mac-365-ja_JP", "mac-365-en_US"}) {
    for (const char* code :
         {"0„a\"", "0\"a„", "0〞a〟", "0„a‟", "0“a”", "0\"a“", "0“a\"", "0\"“\"“", "0\\““", "0“a", "0〝"}) {
      ExpectVerdict(profile, code, kRefuse);
    }
  }
  for (const char* code : {"0\"a”", "0”a\"", "0＂a\"", "0\"a＂"}) {
    ExpectVerdict("mac-365-en_US", code, kRefuse);
  }
}

// Under ja-JP `”` reads as `"`, and `＂` opens a quote only `"` closes.
TEST(FormulonCApiNumFmtEntry, JaReadsRightCurlyQuoteAsDoubleQuote) {
  for (const char* code : {"0\"a”", "0”a\"", "0＂a\""}) {
    EXPECT_EQ(EnteredCode("mac-365-ja_JP", code), "0\"a\"") << code;
  }
  for (const char* code : {"0＂a＂", "0\"a＂"}) {
    ExpectVerdict("mac-365-ja_JP", code, kRefuse);
  }
}

// Under zh-TW `”` and `＂` read as they do under ja-JP.
TEST(FormulonCApiNumFmtEntry, ZhTwReadsQuoteGlyphsAsJaJpDoes) {
  for (const char* code : {"0\"a”", "0”a\"", "0＂a\""}) {
    EXPECT_EQ(EnteredCode("mac-365-zh_TW", code), "0\"a\"") << code;
  }
  for (const char* code : {"0＂a＂", "0\"a＂"}) {
    ExpectVerdict("mac-365-zh_TW", code, kRefuse);
  }
}

// Under zh-CN and ko-KR `＂` reads as `"` and `”` is its own pair.
TEST(FormulonCApiNumFmtEntry, ZhCnAndKoReadFullwidthQuoteAsDoubleQuote) {
  for (const char* profile : {"mac-365-zh_CN", "mac-365-ko_KR"}) {
    for (const char* code : {"0＂a＂", "0\"a＂", "0＂a\"", "0”a”"}) {
      EXPECT_EQ(EnteredCode(profile, code), "0\"a\"") << profile << " " << code;
    }
    for (const char* code : {"0\"a”", "0”a\""}) {
      ExpectVerdict(profile, code, kRefuse);
    }
  }
}

// Every other locale reads each glyph as its own pair.
TEST(FormulonCApiNumFmtEntry, OtherLocalesReadEachQuoteGlyphAsItsOwnPair) {
  for (const char* profile : {"mac-365-de_DE", "mac-365-fr_FR", "mac-365-th_TH", "mac-365-ru_RU", "mac-365-nl_NL"}) {
    for (const char* code : {"0”a”", "0＂a＂", "0„a„"}) {
      EXPECT_EQ(EnteredCode(profile, code), "0\"a\"") << profile << " " << code;
    }
    for (const char* code : {"0\"a”", "0”a\"", "0＂a\"", "0\"a＂"}) {
      ExpectVerdict(profile, code, kRefuse);
    }
  }
}

// A `"` inside a glyph quote is text, held escaped.
TEST(FormulonCApiNumFmtEntry, DoubleQuoteInsideAQuoteGlyphPairIsText) {
  WorkbookGuard wb;
  ASSERT_EQ(fm_workbook_create_for_profile("mac-365-en_US", &wb.handle), 0);
  uint32_t id = 0;
  ASSERT_EQ(fm_workbook_add_number_format(wb.handle, "0„\"„", &id), 0);
  int32_t present = 0;
  const char* code = nullptr;
  ASSERT_EQ(fm_workbook_get_number_format(wb.handle, id, &present, &code), 0);
  ASSERT_NE(code, nullptr);
  EXPECT_STREQ(code, "0\\\"");
  fm_value_t value{};
  value.kind = FM_VALUE_KIND_NUMBER;
  value.u.number = 45356.0;
  const char* text = nullptr;
  int32_t status = -1;
  ASSERT_EQ(fm_workbook_format_value(wb.handle, &value, code, &text, &status), 0);
  EXPECT_STREQ(text, "45356\"");
}
