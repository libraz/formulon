#include "eval/text_format/format_localize.h"

#include <cmath>
#include <cstddef>
#include <string>
#include <string_view>

#include "eval/builtins/text_format.h"
#include "eval/eval_profile_scope.h"
#include "eval/text_format/number_format.h"
#include "excel_profile.h"
#include "gtest/gtest.h"
#include "utils/arena.h"
#include "value.h"

namespace formulon {
namespace text_format {
namespace {

using number_format_detail::localize_format;
using number_format_detail::LocalizedFormat;

constexpr ExcelProfile kDe{ExcelHost::kMac365, ExcelLocale::kDeDE};
constexpr ExcelProfile kFr{ExcelHost::kMac365, ExcelLocale::kFrFR};
constexpr ExcelProfile kZh{ExcelHost::kMac365, ExcelLocale::kZhCN};
constexpr ExcelProfile kTh{ExcelHost::kMac365, ExcelLocale::kThTH};

LocalizedFormat Localize(std::string_view fmt, ExcelProfile profile) {
  return localize_format(fmt, FormatDialect::kLocalized, profile);
}

struct Rendered {
  FormatStatus status;
  std::string text;
};

Rendered Render(double value, std::string_view fmt, ExcelProfile profile,
                FormatDialect dialect = FormatDialect::kLocalized) {
  const eval::ScopedEvalProfile scope(profile);
  Rendered r{FormatStatus::kOk, {}};
  r.status = apply_format(value, fmt, r.text, false, dialect);
  return r;
}

TEST(FormatLocalize, SeparatorsMapOntoTheInvariantSpelling) {
  EXPECT_EQ(Localize("#.##0,00", kDe).text, "#,##0.00");
  EXPECT_EQ(Localize("0.0E+00", kDe).text, "0,0E+00");
  EXPECT_EQ(Localize("# ##0,00", kFr).text, "#,##0.00");
  // fr-FR has no `.` separator, and a blank outside digit placeholders is text.
  EXPECT_EQ(Localize("0.00", kFr).text, "0\\.00");
  EXPECT_EQ(Localize("h:mm AM/PM", kFr).text, "h:mm AM/PM");
  // Quoted text and escape payloads are copied unchanged.
  EXPECT_EQ(Localize("0,0\"a,b.\"\\.", kDe).text, "0.0\"a,b.\"\\.");
  EXPECT_EQ(Localize("#,##0.00", mac_365_en_us_profile()).text, "#,##0.00");
}

TEST(FormatLocalize, ColourNamesFollowTheLocale) {
  EXPECT_EQ(Localize("0;[Rot]0", kDe).text, "0;[Red]0");    // locale_tokens.text_color_rot
  EXPECT_EQ(Localize("0;[Rouge]0", kFr).text, "0;[Red]0");  // locale_tokens.text_color_rouge
  EXPECT_EQ(Localize("[红色]0", kZh).text, "[Red]0");       // locale_tokens.text_color_hongse
  EXPECT_EQ(Localize("[赤]0", mac_365_ja_jp_profile()).text, "[Red]0");
  EXPECT_EQ(Localize("[色12]0", mac_365_ja_jp_profile()).text, "[Color12]0");
  EXPECT_FALSE(Localize("0;[Red]0", kDe).valid);  // locale_tokens.text_color_red
  EXPECT_FALSE(Localize("0;[Red]0", kTh).valid);
  EXPECT_FALSE(Localize("[Red]0", mac_365_ja_jp_profile()).valid);
  EXPECT_TRUE(Localize("[Red]0", mac_365_en_us_profile()).valid);
}

TEST(FormatLocalize, GeneralKeywordFollowsTheLocale) {
  EXPECT_EQ(Localize("Standard", kDe).text, "General");    // locale_tokens.text_general_standard
  EXPECT_EQ(Localize("G/通用格式", kZh).text, "General");  // locale_tokens.text_general_g_tongyong
  EXPECT_EQ(Localize("G/標準", mac_365_ja_jp_profile()).text, "General");
  EXPECT_FALSE(Localize("General", kDe).valid);  // locale_tokens.text_general_english
  EXPECT_FALSE(Localize("General", kZh).valid);
  EXPECT_TRUE(Localize("General", kTh).valid);
}

TEST(FormatLocalize, StoredCodesAreAlreadyInvariant) {
  const LocalizedFormat stored = localize_format("#,##0.00;[Red]General", FormatDialect::kStored, kDe);
  EXPECT_TRUE(stored.valid);
  EXPECT_EQ(stored.text, "#,##0.00;[Red]General");
}

TEST(FormatLocalizeRender, LocaleDateLetters) {
  // text_format.text_era_ggge_reiwa: de-DE `m` is a minute and `d` is text.
  EXPECT_EQ(Render(45383, "ggge年m月d日", kDe).text, "2024年0月d日");
  EXPECT_EQ(Render(45383, "ggge年m月d日", kFr).text, "2024年4月d日");
  EXPECT_EQ(Render(45366, "yyyy-mm-dd h:mm", kDe).text, "yyyy-00-dd 0:00");
  EXPECT_EQ(Render(45292, "TTTT", kDe).text, "Montag");   // locale_tokens.weekdays_utututut
  EXPECT_EQ(Render(45292, "JJJJ", kDe).text, "2024");     // locale_tokens.weekdays_ujujujuj
  EXPECT_EQ(Render(45292, "jjjj", kFr).text, "lundi");    // locale_tokens.weekdays_jjjj
  EXPECT_EQ(Render(45292, "mmmm", kFr).text, "janvier");  // locale_tokens.weekdays_mmmm
  EXPECT_EQ(Render(45292, "mmmm", kDe).text, "00");       // locale_tokens.weekdays_mmmm
  EXPECT_EQ(Render(45383, "aaaa", kFr).text, "2024");     // text_format.text_dow_aaaa
  EXPECT_EQ(Render(45383, "MMM", kDe).text, "Apr");       // locale_tokens.months_umumum
}

TEST(FormatLocalizeRender, SlashBetweenDateLettersIsRejected) {
  EXPECT_EQ(Render(45366, "yyyy/m/d", kDe).status, FormatStatus::kValueError);  // text_format.text_date_slash
  EXPECT_EQ(Render(45366, "yyyy/m/d", kFr).status, FormatStatus::kValueError);
  EXPECT_EQ(Render(45366, "yyyy/m/d", kZh).text, "2024/3/15");
  EXPECT_EQ(Render(0.75, "h:mm AM/PM", kDe).text, "6:00 PM");
}

TEST(FormatLocalizeRender, LocaleNumberSyntax) {
  EXPECT_EQ(Render(150000000000.0, "0.0E+00", kDe).text, "1.500E+08");  // text_format.text_sci_one_digit_mantissa
  EXPECT_EQ(Render(150000000000.0, "0.0E+00", kFr).text, "1.5E+10");
  EXPECT_EQ(Render(1234567, "#,##0", kDe).text, "1234567,0");     // text_format.text_thousands_basic
  EXPECT_EQ(Render(-1234.5, "# ##0,00", kFr).text, "-1 234,50");  // locale_tokens.text_group_space_decimal_comma
  EXPECT_EQ(Render(-1234.5, "0.00", kFr).text, "-12.35");         // locale_tokens.text_decimal_point
  EXPECT_EQ(Render(-1234.5, "Standard", kDe).text, "-1234,5");    // locale_tokens.text_general_standard
  // text_format.text_fraction_single_digit: the fr-FR blank groups digits, so `# ?/?` is malformed.
  EXPECT_EQ(Render(0.5, "# ?/?", kFr).status, FormatStatus::kValueError);
  EXPECT_EQ(Render(0.5, "# ?/?", kDe).text, " 1/2");
  // A stored code renders with the locale's separators.
  EXPECT_EQ(Render(1234.5, "#,##0.00", kDe, FormatDialect::kStored).text, "1.234,50");
}

TEST(FormatLocalizeRender, SubnormalScientificFollowsLocaleIntegerGroup) {
  const double tiny = std::ldexp(1.0, -1024);  // subnormal above the flush-to-zero threshold
  EXPECT_EQ(Render(tiny, "0.00E+00", mac_365_en_us_profile()).text, "0.00E-01");
  EXPECT_EQ(Render(tiny, "0.00E+00", mac_365_ja_jp_profile()).text, "0.00E-01");
  EXPECT_EQ(Render(tiny, "0.00E+00", kFr).text, "0.00E-03");  // subnormal_text_render.sci2_pa
  EXPECT_EQ(Render(tiny, "0.00E+00", kDe).text, "0.000E-04");
}

TEST(FormatLocalizeRender, BlankRunAfterPlaceholderGroupsInFraction) {
  EXPECT_EQ(Render(0.5, "#  #/#", kFr).status, FormatStatus::kValueError);  // text_format.tf_frac_rule_016
  EXPECT_EQ(Localize("#  #", kFr).text, "#,,#");
  EXPECT_EQ(Localize("# a  #", kFr).text, "#,a  #");
}

TEST(FormatLocalizeRender, FractionIntegerGroupSeparatorCounts) {
  EXPECT_EQ(Render(0.5, "0.0 ?/?", kDe).text, "00 1/2");  // text_format.tf_frac_rule_err_001
  // The comma is the decimal separator in de, which a fraction format rejects (tf_grouped_integer_fraction).
  EXPECT_EQ(Render(1234.5, "#,##0 ?/?", kDe).status, FormatStatus::kValueError);
  EXPECT_EQ(Render(0.5, "0,0 ?/?", kDe).status, FormatStatus::kValueError);
}

TEST(FormatLocalizeRender, FractionIntegerGroupsInLocaleSymbol) {
  EXPECT_EQ(Render(1234.5, "#.##0 ?/?", kDe).text, "1.234 1/2");  // text_format.tf_fraction_dot_grouped_integer
  EXPECT_EQ(Render(1234567.25, "#.##0 ?/?", kDe).text, "1.234.567 1/4");
  EXPECT_EQ(Render(-1234.75, "#.##0 ?\?/?\?", kDe).text, "-1.234  3/4 ");
  EXPECT_EQ(Render(1234.5, "# ##0 ?/?", kDe).text, "1 234 1/2");  // text_format.tf_fraction_space_inside_integer
  EXPECT_EQ(Render(1234.5, "# ##0 ?/?", kFr).status, FormatStatus::kValueError);
}

Value TextOf(double number, std::string_view format, ExcelProfile profile) {
  const eval::ScopedEvalProfile scope(profile);
  static Arena arena;
  const Value args[2] = {Value::number(number), Value::text(arena.intern(format))};
  return eval::text_builtin_impl(args, 2, arena, false);
}

TEST(FormatLocalizeRender, DecimalCapReadsTheLocalizedFormat) {
  const std::string over(128, '0');
  // en: '.' is the decimal point; de: '.' groups and ',' is the decimal point.
  EXPECT_TRUE(TextOf(1.0, "0." + over, mac_365_en_us_profile()).is_error());
  EXPECT_TRUE(TextOf(1.0, "0." + over, mac_365_ja_jp_profile()).is_error());
  EXPECT_FALSE(TextOf(1.0, "0." + over, kDe).is_error());  // text_format.text_decimals_128_over
  EXPECT_TRUE(TextOf(1.0, "0," + over, kDe).is_error());
  EXPECT_FALSE(TextOf(1.0, "0." + over, kFr).is_error());
}

TEST(FormatLocalizeRender, InvariantGapsAcrossLocales) {
  const ExcelProfile en = mac_365_en_us_profile();
  EXPECT_EQ(Render(-1234.5, "0,0E+00", en).text, "-1,235E+00");     // locale_tokens.text_sci_comma
  EXPECT_EQ(Render(-1234.5, "#.##0,00", en).text, "-1234.5000");    // locale_tokens.text_group_dot_decimal_comma
  EXPECT_EQ(Render(45383, "bbbb", kDe).text, "2567");               // locale_tokens.text_buddhist_year_bbbb
  EXPECT_EQ(Render(45383, "bb", en).text, "67");                    // locale_tokens.text_buddhist_year_bb
  EXPECT_EQ(Render(0.75, "h:mm 上午/下午", en).text, "6:00 下午");  // locale_tokens.text_ampm_zh
  EXPECT_EQ(Render(0.25, "h:mm 上午/下午", kFr).text, "6:00 上午");
  EXPECT_EQ(Render(0.75, "h:mm 午前/午後", en).text, "18:00 午前/午後");  // locale_tokens.text_ampm_ja
}

TEST(FormatLocalizeRender, DbNumDigitsFollowTheLocale) {
  // text_format.text_dbnum1_with_era
  EXPECT_EQ(Render(45383, "[DBNum1]ggge年m月d日", kZh).text, "二○二四年四月一日");
  EXPECT_EQ(Render(1234, "[DBNum2]0", kZh).text, "壹贰叁肆");  // text_format.text_dbnum2
}

TEST(FormatLocalizeRender, TextSectionKeepsTheSeparatorsAsTyped) {
  const auto render = [](std::string_view fmt, ExcelProfile profile, FormatDialect dialect) {
    const eval::ScopedEvalProfile scope(profile);
    std::string out;
    EXPECT_EQ(apply_text_format("abc", fmt, out, dialect), FormatStatus::kOk) << fmt;
    return out;
  };
  for (const char* fmt : {"@, -", "@. -", "0;0;0;@,"}) {
    const std::string expected = fmt[0] == '0' ? "abc," : "abc" + std::string(fmt + 1);
    EXPECT_EQ(render(fmt, mac_365_en_us_profile(), FormatDialect::kLocalized), expected) << fmt;
    EXPECT_EQ(render(fmt, kDe, FormatDialect::kStored), expected) << fmt;
  }
  EXPECT_EQ(render("@. -", kDe, FormatDialect::kLocalized), "abc. -");
}

TEST(FormatLocalizeRender, ADecimalCommaBesideTheTextPlaceholderRefusesTheFormat) {
  for (const ExcelProfile profile : {kDe, kFr}) {
    const eval::ScopedEvalProfile scope(profile);
    for (const char* fmt : {"@, x", "0;0;0;@,"}) {
      std::string out;
      EXPECT_EQ(apply_text_format("abc", fmt, out, FormatDialect::kLocalized), FormatStatus::kValueError) << fmt;
    }
    std::string quoted;
    EXPECT_EQ(apply_text_format("abc", "@\", x\"", quoted, FormatDialect::kLocalized), FormatStatus::kOk);
    EXPECT_EQ(quoted, "abc, x");
  }
}

TEST(FormatLocalizeRender, AmPmMarkerSpellsTheCodeLettersInEastAsianLocales) {
  const ExcelProfile profiles[] = {
      mac_365_ja_jp_profile(), {ExcelHost::kMac365, ExcelLocale::kKoKR}, kZh, {ExcelHost::kMac365, ExcelLocale::kZhTW}};
  for (const ExcelProfile profile : profiles) {
    for (const FormatDialect dialect : {FormatDialect::kLocalized, FormatDialect::kStored}) {
      EXPECT_EQ(Render(0.25, "h:mm am/pm", profile, dialect).text, "6:00 am");
      EXPECT_EQ(Render(0.25, "h:mm AM/PM", profile, dialect).text, "6:00 AM");
      EXPECT_EQ(Render(0.25, "Am/Pm", profile, dialect).text, "Am");
      EXPECT_EQ(Render(0.75, "Am/Pm", profile, dialect).text, "Pm");
      EXPECT_EQ(Render(0.25, "am/PM", profile, dialect).text, "am");
      EXPECT_EQ(Render(0.75, "am/PM", profile, dialect).text, "PM");
      EXPECT_EQ(Render(0.25, "aM/pM", profile, dialect).text, "aM");
      EXPECT_EQ(Render(0.75, "aM/pM", profile, dialect).text, "pM");
    }
  }
  EXPECT_EQ(Render(0.25, "h:mm ａｍ/ＰＭ", mac_365_ja_jp_profile()).text, "6:00 am");
  EXPECT_EQ(Render(0.25, "h:mm am/pm", mac_365_en_us_profile()).text, "6:00 AM");
}

TEST(FormatLocalizeRender, MexicanSpanishTextWritesLowerCaseMarkers) {
  const ExcelProfile es_mx{ExcelHost::kMac365, ExcelLocale::kEsMX};
  EXPECT_EQ(Render(0.75, "h:mm AM/PM", es_mx).text, "6:00 pm");
  EXPECT_EQ(Render(0.25, "AM/PM", es_mx).text, "am");
  EXPECT_EQ(Render(0.25, "am/pm", es_mx).text, "am");
}

// A cell writes the locale's marker names only under ids 18 and 19, not under a record with their code; TEXT writes
// them for every code.
TEST(FormatLocalizeRender, SpanishStoredCodeWritesTheLetterMarker) {
  struct Row {
    std::string_view code;
    std::string_view es_es;
    std::string_view es_mx;
  };
  const Row rows[] = {
      {"h:mm AM/PM", "6:00 PM", "6:00 PM"},
      {"h:mm\\ AM/PM", "6:00 PM", "6:00 PM"},
      {"h:mm:ss AM/PM", "6:00:00 PM", "6:00:00 PM"},
      {"h:mm AM/PM;@", "6:00 PM", "6:00 PM"},
      {"AM/PM h:mm", "PM 6:00", "PM 6:00"},
      {"hh:mm AM/PM", "06:00 PM", "06:00 PM"},
      {"h AM/PM", "6 PM", "6 PM"},
      {"AM/PM", "PM", "PM"},
      {"h:ss AM/PM", "6:00 PM", "6:00 PM"},
      {"h:mm AM/PM ss", "6:00 PM 00", "6:00 PM 00"},
      {"h:mm \"x\" AM/PM", "6:00 x PM", "6:00 x PM"},
      {"h:mm:ss.0 AM/PM", "6:00:00,0 PM", "6:00:00.0 PM"},
      {"[$-409]h:mm AM/PM", "6:00 PM", "6:00 PM"},
  };
  const ExcelProfile es_es{ExcelHost::kMac365, ExcelLocale::kEsES};
  const ExcelProfile es_mx{ExcelHost::kMac365, ExcelLocale::kEsMX};
  for (const Row& row : rows) {
    EXPECT_EQ(Render(0.75, row.code, es_es, FormatDialect::kStored).text, row.es_es) << row.code;
    EXPECT_EQ(Render(0.75, row.code, es_mx, FormatDialect::kStored).text, row.es_mx) << row.code;
  }
  EXPECT_EQ(Render(0.75, "AM/PM h:mm", es_es).text, "p.\u202Fm. 6:00");
  EXPECT_EQ(Render(0.75, "hh:mm AM/PM", es_mx).text, "06:00 pm");
}

TEST(FormatLocalizeRender, TextRefusesAnElapsedTimeBesideAMarker) {
  for (std::size_t i = 0; i < 14U; ++i) {
    const ExcelProfile profile{ExcelHost::kMac365, static_cast<ExcelLocale>(i)};
    SCOPED_TRACE(i);
    // Dutch and Russian spell the hour, and Russian the minute, in letters of their own.
    const std::string code = profile.locale == ExcelLocale::kNlNL   ? "[u]:mm"
                             : profile.locale == ExcelLocale::kRuRU ? "[ч]:мм"
                                                                    : "[h]:mm";
    EXPECT_EQ(Render(0.75, code, profile).text, "18:00");
    EXPECT_EQ(Render(0.75, code + " AM/PM", profile).status, FormatStatus::kValueError);
    EXPECT_EQ(Render(0.75, code + " 上午/下午", profile).status, FormatStatus::kValueError);
  }
  for (const ExcelLocale locale : {ExcelLocale::kJaJP, ExcelLocale::kEsES}) {
    const ExcelProfile profile{ExcelHost::kMac365, locale};
    for (const std::string code : {"[m]:ss", "[s]"}) {
      EXPECT_EQ(Render(1.75, code, profile).text, code == "[s]" ? "151200" : "2520:00");
      EXPECT_EQ(Render(1.75, code + " AM/PM", profile).status, FormatStatus::kValueError) << code;
      EXPECT_EQ(Render(1.75, code + " 上午/下午", profile).status, FormatStatus::kValueError) << code;
    }
  }
  for (const ExcelLocale locale : {ExcelLocale::kEsES, ExcelLocale::kEsMX}) {
    const Rendered letters = Render(0.75, "[h]:mm a/p", ExcelProfile{ExcelHost::kMac365, locale});
    EXPECT_EQ(letters.status, FormatStatus::kOk);
    EXPECT_EQ(letters.text, "18:00 00/p");
  }
}

// Excel refuses a file whose number format holds the pair, so a kept record draws its cell as General.
TEST(FormatLocalizeRender, StoredCodeRefusesAnElapsedTimeBesideAMarker) {
  for (const ExcelProfile profile : {mac_365_en_us_profile(), ExcelProfile{ExcelHost::kMac365, ExcelLocale::kEsES},
                                     ExcelProfile{ExcelHost::kMac365, ExcelLocale::kEsMX}}) {
    for (const char* code : {"[h]:mm AM/PM", "[h]:mm:ss AM/PM", "[m]:ss AM/PM", "[s] AM/PM", "[h]:mm A/P", "[m]:ss A/P",
                             "[s] A/P", "[h]:mm 上午/下午", "[m]:ss 上午/下午", "[s] 上午/下午"}) {
      EXPECT_EQ(Render(0.75, code, profile, FormatDialect::kStored).status, FormatStatus::kValueError) << code;
    }
    EXPECT_EQ(Render(1.75, "[h]:mm:ss", profile, FormatDialect::kStored).text, "42:00:00");
    // Each section is judged on its own.
    EXPECT_EQ(Render(1.75, "[h]:mm;h:mm AM/PM", profile, FormatDialect::kStored).text, "42:00");
  }
}

// Excel does not store the code: the cell keeps its earlier format.
TEST(FormatLocalizeRender, EntryRefusesAnElapsedTimeBesideAChineseMarker) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  for (const char* code : {"[h]:mm 上午/下午", "[m]:ss 上午/下午", "[s] 上午/下午"}) {
    EXPECT_FALSE(text_format::entry_accepts_format(code)) << code;
  }
  EXPECT_TRUE(text_format::entry_accepts_format("h:mm 上午/下午"));
}

TEST(FormatLocalizeRender, TextRefusesADecimalPointAheadOfTheFirstDateToken) {
  const ExcelProfile es_mx{ExcelHost::kMac365, ExcelLocale::kEsMX};
  for (const ExcelProfile profile : {mac_365_en_us_profile(), mac_365_ja_jp_profile(), es_mx}) {
    EXPECT_EQ(Render(45356.0, "TT.MM.JJJJ", profile).status, FormatStatus::kValueError);
  }
  EXPECT_EQ(Render(45356.0, "dd.mm.yyyy", mac_365_en_us_profile()).text, "05.03.2024");
  EXPECT_EQ(Render(45356.0, "dd.mm.aaaa", es_mx).text, "05.03.2024");
  // Where `.` is not the decimal point it stays a literal.
  EXPECT_EQ(Render(45356.0, "TT.MM.JJJJ", kDe).text, "05.03.2024");
  EXPECT_EQ(Render(45356.0, "TT.MM.JJJJ", {ExcelHost::kMac365, ExcelLocale::kEsES}).text, "TT.03.JJJJ");
}

// An elapsed-time unit spelled with a multi-byte letter is as wide as its letters, not its bytes.
TEST(FormatLocalize, ElapsedUnitWidthCountsLetters) {
  constexpr ExcelProfile kRu{ExcelHost::kMac365, ExcelLocale::kRuRU};
  EXPECT_EQ(Localize("[\xD1\x87]", kRu).text, "[h]");                              // [ч]
  EXPECT_EQ(Localize("[\xD1\x87\xD1\x87]", kRu).text, "[hh]");                     // [чч]
  EXPECT_EQ(Render(5.0 / 24.0, "[\xD1\x87]:\xD0\xBC\xD0\xBC", kRu).text, "5:00");  // [ч]:мм
}

}  // namespace
}  // namespace text_format
}  // namespace formulon
