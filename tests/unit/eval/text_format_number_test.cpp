//
// Unit tests for the number-format engine driving TEXT() through the
// numeric side of Excel's format-string language. Date/time coverage lives
// in `text_format_date_test.cpp`; top-level TEXT semantics (value
// coercion, text section, error propagation) live in
// `value_numbervalue_test.cpp`.

#include <cmath>
#include <cstdlib>
#include <limits>
#include <string>
#include <string_view>
#include <utility>

#include "eval/eval_profile_scope.h"
#include "eval/text_format/display_text.h"
#include "eval/text_format/number_format.h"
#include "gtest/gtest.h"

namespace formulon {
namespace text_format {
namespace {

// Convenience wrapper: render `value` through `format` and return the
// resulting string. On any engine failure the returned optional is empty.
std::string Render(double value, std::string_view format) {
  const eval::ScopedEvalProfile profile_scope(mac_365_ja_jp_profile());
  std::string out;
  const FormatStatus s = apply_format(value, format, out);
  EXPECT_EQ(s, FormatStatus::kOk);
  return out;
}

// `Render` under en-US, where the English `General` keyword is accepted.
std::string RenderEnUs(double value, std::string_view format) {
  const eval::ScopedEvalProfile profile_scope(mac_365_en_us_profile());
  std::string out;
  const FormatStatus s = apply_format(value, format, out);
  EXPECT_EQ(s, FormatStatus::kOk);
  return out;
}

// ---------------------------------------------------------------------------
// Integer-only formats (no decimal point)
// ---------------------------------------------------------------------------

TEST(NumberFormatIntegers, LargeFiniteValuesProduceCompleteDigitsWithoutNulls) {
  const std::string digits = "1" + std::string(308, '0');
  EXPECT_EQ(Render(1E308, "0"), digits);
  EXPECT_EQ(Render(-1E308, "0.00"), "-" + digits + ".00");
  const auto display = format_value_for_display(Value::number(1E308), "0", false, mac_365_ja_jp_profile());
  EXPECT_EQ(display.status, DisplayStatus::kOk);
  EXPECT_EQ(display.text, digits);
}

TEST(NumberFormatIntegers, MaximumFiniteDoubleCanRoundBeyondItsBinaryRange) {
  const double value = std::numeric_limits<double>::max();
  const std::string expected = "179769313486232" + std::string(294, '0');
  EXPECT_EQ(Render(value, "0"), expected);
  EXPECT_EQ(Render(-value, "0"), "-" + expected);
  // General budgets 11 characters; the three-digit exponent leaves four fractional digits.
  EXPECT_EQ(RenderEnUs(value, "General"), "1.7977E+308");
}

TEST(NumberFormatPercent, ScalingOverflowReturnsOverflowWithoutAppending) {
  std::string out = "prefix";
  EXPECT_EQ(apply_format(1E307, "0%", out), FormatStatus::kOverflow);
  EXPECT_EQ(out, "prefix");
  const auto display = format_value_for_display(Value::number(1E307), "0%", false, mac_365_ja_jp_profile());
  EXPECT_EQ(display.status, DisplayStatus::kOverflow);
  EXPECT_EQ(display.text, "########");
}

TEST(NumberFormatScientific, WideRequiredMantissaPaddingRemainsRenderable) {
  const std::string format = std::string(310, '0') + "E+00";
  std::string out;
  EXPECT_EQ(apply_format(1E308, format, out), FormatStatus::kOk);
  EXPECT_EQ(out.size(), 314U);
  EXPECT_EQ(out.substr(310), "E+00");
  EXPECT_EQ(out[0], '0');
  EXPECT_EQ(out[1], '1');
}

TEST(NumberFormatScientific, ZeroFillsEveryIntegerPlaceholder) {
  // Mac Excel 16.113.4 TEXT().
  EXPECT_EQ(Render(0.0, "##0.0E+0"), "000.0E+0");
  EXPECT_EQ(Render(-0.0, "##0.0E+0"), "000.0E+0");
  EXPECT_EQ(Render(0.0, "#0.0E+0"), "00.0E+0");
  EXPECT_EQ(Render(0.0, "#.0E+0"), "0.0E+0");
  EXPECT_EQ(Render(0.0, "#E+0"), "0E+0");
  EXPECT_EQ(Render(0.0, "###0.00E+0"), "0000.00E+0");
  EXPECT_EQ(Render(0.001, "##0.0E+0"), "1.0E-3");
  EXPECT_EQ(Render(5.0, "##0.0E+0"), "5.0E+0");
}

TEST(NumberFormatScientific, ExcessiveEngineeringGroupOverflowLeavesOutputUntouched) {
  const std::string format = std::string(1000, '0') + "E+00";
  std::string out = "prefix";
  EXPECT_EQ(apply_format(1E-300, format, out), FormatStatus::kOverflow);
  EXPECT_EQ(out, "prefix");
}

TEST(NumberFormatIntegers, ZeroPad) {
  EXPECT_EQ(Render(5.0, "000"), "005");
}

TEST(NumberFormatIntegers, ZeroPadMany) {
  EXPECT_EQ(Render(42.0, "00000"), "00042");
}

TEST(NumberFormatIntegers, HashNoPad) {
  EXPECT_EQ(Render(5.0, "###"), "5");
}

TEST(NumberFormatIntegers, MixedHashZero) {
  EXPECT_EQ(Render(5.0, "##0"), "5");
}

TEST(NumberFormatIntegers, PadPlaceholderUsesSpace) {
  // `?` reserves a position without zero-padding it.
  EXPECT_EQ(Render(5.0, "?0"), " 5");
}

TEST(NumberFormatIntegers, PadPlaceholdersBlankInsignificantZeros) {
  // Mac Excel 16.113.4 TEXT() and cell display agree on every row.
  EXPECT_EQ(Render(0.0, "??"), "  ");
  EXPECT_EQ(Render(0.0, "?0"), " 0");
  EXPECT_EQ(Render(0.0, "\"-\"??"), "-  ");
  EXPECT_EQ(Render(0.0, "?.?"), " . ");
  EXPECT_EQ(Render(0.0, "?.??"), " .  ");
  EXPECT_EQ(Render(0.4, "?.?"), " .4");
  EXPECT_EQ(Render(0.0, "#.?"), ". ");
  EXPECT_EQ(Render(0.0, "0.?"), "0. ");
  EXPECT_EQ(Render(0.5, "0.??"), "0.5 ");
  EXPECT_EQ(Render(1.0, "0.??"), "1.  ");
  EXPECT_EQ(Render(0.5, "0.?#"), "0.5");
  EXPECT_EQ(Render(0.5, "0.#?"), "0.5 ");
  EXPECT_EQ(Render(1.25, "0.?0"), "1.25");
  EXPECT_EQ(Render(1.5, "#,##0.0?"), "1.5 ");
}

TEST(NumberFormatIntegers, ThousandsSeparator) {
  EXPECT_EQ(Render(1234567.0, "#,##0"), "1,234,567");
}

TEST(NumberFormatIntegers, ThousandsSeparatorSmall) {
  EXPECT_EQ(Render(12.0, "#,##0"), "12");
}

TEST(NumberFormatIntegers, Negative) {
  EXPECT_EQ(Render(-5.0, "000"), "-005");
}

TEST(NumberFormatIntegers, Zero) {
  EXPECT_EQ(Render(0.0, "000"), "000");
}

// ---------------------------------------------------------------------------
// Decimal formats
// ---------------------------------------------------------------------------

TEST(NumberFormatDecimal, TwoDecimalPlaces) {
  EXPECT_EQ(Render(3.14159, "0.00"), "3.14");
}

TEST(NumberFormatDecimal, RoundUp) {
  EXPECT_EQ(Render(3.145, "0.00"), "3.15");
}

TEST(NumberFormatDecimal, RoundDown) {
  EXPECT_EQ(Render(3.144, "0.00"), "3.14");
}

TEST(NumberFormatDecimal, ZeroWithDecimals) {
  EXPECT_EQ(Render(0.0, "0.00"), "0.00");
}

TEST(NumberFormatDecimal, Negative) {
  EXPECT_EQ(Render(-1.5, "0.00"), "-1.50");
}

TEST(NumberFormatDecimal, HashFractional) {
  // "#.##" trims trailing zero fraction digits.
  EXPECT_EQ(Render(1.5, "#.##"), "1.5");
}

TEST(NumberFormatDecimal, HashFractionalIntegerResult) {
  EXPECT_EQ(Render(1.0, "#.##"), "1.");
}

TEST(NumberFormatDecimal, CombinedThousandsAndDecimal) {
  EXPECT_EQ(Render(1234.5, "#,##0.00"), "1,234.50");
}

// ---------------------------------------------------------------------------
// Percent
// ---------------------------------------------------------------------------

TEST(NumberFormatPercent, BasicHalf) {
  EXPECT_EQ(Render(0.5, "0%"), "50%");
}

TEST(NumberFormatPercent, TwoDecimal) {
  EXPECT_EQ(Render(0.1234, "0.00%"), "12.34%");
}

TEST(NumberFormatPercent, NegativePercent) {
  EXPECT_EQ(Render(-0.25, "0%"), "-25%");
}

// ---------------------------------------------------------------------------
// Trailing commas (scale by 1e3)
// ---------------------------------------------------------------------------

TEST(NumberFormatScale, TrailingCommaDividesByThousand) {
  EXPECT_EQ(Render(1200000.0, "#,##0,"), "1,200");
}

TEST(NumberFormatScale, DoubleTrailingCommaDividesByMillion) {
  // 2_700_000 / 1e6 = 2.7, rounds unambiguously up to 3.
  EXPECT_EQ(Render(2700000.0, "0,,"), "3");
}

TEST(NumberFormatScale, TrailingCommaAfterFractionDigits) {
  // The scaling comma sits behind the fractional placeholder, so it follows
  // the last digit placeholder rather than the decimal point.
  EXPECT_EQ(Render(1234567.0, "0.0,"), "1234.6");
}

TEST(NumberFormatScale, DoubleTrailingCommaAfterFractionDigits) {
  EXPECT_EQ(Render(1234567.0, "0.00,,"), "1.23");
}

TEST(NumberFormatScale, TrailingCommaKeepsGroupSeparator) {
  // The leading `#,##` still groups; only the comma past the last digit
  // placeholder scales.
  EXPECT_EQ(Render(1234567.0, "#,##0.0,"), "1,234.6");
}

TEST(NumberFormatScale, TrailingCommaBeforeLiteralSuffix) {
  EXPECT_EQ(Render(1234567.0, "#,##0.0,\"K\""), "1,234.6K");
}

TEST(NumberFormatScale, GroupSeparatorWithFractionIsNotScaled) {
  // A group separator inside the integer part never scales the value.
  EXPECT_EQ(Render(1234567.891, "#,##0.00"), "1,234,567.89");
}

// ---------------------------------------------------------------------------
// Literal commas
// ---------------------------------------------------------------------------

// A comma that opens a number section or follows a quoted or escaped literal is literal text, as Excel renders it;
// one after a digit placeholder still groups or scales.
TEST(NumberFormatLiteralComma, CommaAfterALiteralIsText) {
  const std::pair<const char*, const char*> rows[] = {
      {",0", ",45356"},         {",##0", ",45356"},   {"\"x\",##0", "x,45356"}, {"\\#,##0", "#,45356"},
      {"\"#\",##0", "#,45356"}, {"\\#,\"a\"", "#,a"}, {"0\"x\",0", "4535x,6"},  {"#,##0", "45,356"},
  };
  for (const auto& [format, text] : rows) {
    EXPECT_EQ(Render(45356.0, format), text) << format;
    EXPECT_EQ(RenderEnUs(45356.0, format), text) << format;
  }
  EXPECT_EQ(Render(-45356.0, "0;\"x\",##0"), "x,45356");
  EXPECT_EQ(Render(45356000.0, "0,"), "45356");
  EXPECT_EQ(Render(45356000.0, "0,,"), "45");
}

// ---------------------------------------------------------------------------
// Decimal ties (rounded on Excel's 15-significant-digit decimal view)
// ---------------------------------------------------------------------------

TEST(NumberFormatTies, HalfAwayFromZeroBelowBinaryValue) {
  // 1.005 is stored just under its decimal value; Excel still rounds up.
  EXPECT_EQ(Render(1.005, "0.00"), "1.01");
}

TEST(NumberFormatTies, HalfAwayFromZeroNegative) {
  EXPECT_EQ(Render(-1.005, "0.00"), "-1.01");
}

TEST(NumberFormatTies, HalfAwayFromZeroCarriesIntoIntegerPart) {
  EXPECT_EQ(Render(9.995, "0.00"), "10.00");
  EXPECT_EQ(Render(99.995, "0.00"), "100.00");
}

TEST(NumberFormatTies, HalfAwayFromZeroMoreTies) {
  EXPECT_EQ(Render(2.675, "0.00"), "2.68");
  EXPECT_EQ(Render(8.835, "0.00"), "8.84");
  EXPECT_EQ(Render(0.045, "0.00"), "0.05");
}

TEST(NumberFormatTies, BelowTieStillRoundsDown) {
  // Only genuine 15-digit ties move: 1.0049999 is short of the boundary.
  EXPECT_EQ(Render(1.0049999, "0.00"), "1.00");
  EXPECT_EQ(Render(0.0449, "0.00"), "0.04");
}

TEST(NumberFormatTies, BinaryResidueIsRemoved) {
  // 0.1 + 0.2 == 0.30000000000000004; the 15-digit view is a flat 0.3.
  EXPECT_EQ(Render(0.1 + 0.2, "0.00"), "0.30");
  EXPECT_EQ(Render(0.1 + 0.2, "0.00000000000000000"), "0.30000000000000000");
}

TEST(NumberFormatTies, LargeIntegerIsNotNudged) {
  // The tie correction must not perturb magnitudes whose ULP exceeds 0.5.
  EXPECT_EQ(Render(9.0e15, "0"), "9000000000000000");
}

TEST(NumberFormatTies, IntegerPast15SignificantDigitsIsZeroed) {
  // 2^60 == 1152921504606846976 (19 digits) is exactly representable, so
  // "%.0f" prints every digit verbatim; Excel shows only the first 15
  // significant digits and zeros the rest, rounding the 15th against the
  // 16th (here 115292150460684|6... rounds the last kept digit up).
  const double v = std::pow(2.0, 60.0);
  EXPECT_EQ(Render(v, "0"), "1152921504606850000");
}

TEST(NumberFormatTies, IntegerPast15SignificantDigitsRoundsDown) {
  // 10^16 exactly: the first 15 significant digits are "100000000000000"
  // followed by a 16th-digit "0", so no round-up carry fires.
  EXPECT_EQ(Render(1.0e16, "0"), "10000000000000000");
}

TEST(NumberFormatTies, ScaledTieUsesScaledValue) {
  // 1005 / 1000 = 1.005, which then ties away from zero.
  EXPECT_EQ(Render(1005.0, "0.00,"), "1.01");
}

// ---------------------------------------------------------------------------
// Scientific notation
// ---------------------------------------------------------------------------

TEST(NumberFormatScientific, ExpPlus) {
  EXPECT_EQ(Render(12345.0, "0.00E+00"), "1.23E+04");
}

TEST(NumberFormatScientific, AllNinesMantissaKeepsItsExponent) {
  EXPECT_EQ(Render(999999999999999.0, "0.00000000000000E+00"), "9.99999999999999E+14");
  EXPECT_EQ(Render(9.99999999999999E+307, "0.00000000000000000E+00"), "9.99999999999999000E+307");
  EXPECT_EQ(Render(999999999999999.0, "0.00E+00"), "1.00E+15");
  // Without an integer placeholder the mantissa stays below 1.
  EXPECT_EQ(Render(1234.5, ".00E+00"), ".12E+04");
  EXPECT_EQ(Render(-0.05, ".00E+00"), "-.50E-01");
  EXPECT_EQ(Render(999.9, ".00E+00"), ".10E+04");
}

TEST(NumberFormatScientific, ExpPlusLargeExponent) {
  EXPECT_EQ(Render(1.5e10, "0.0E+00"), "1.5E+10");
}

TEST(NumberFormatScientific, ExpMinus) {
  // `E-` only emits the sign for negative exponents.
  EXPECT_EQ(Render(12345.0, "0E-00"), "1E04");
}

TEST(NumberFormatScientific, ExpNegativeExponent) {
  EXPECT_EQ(Render(0.0001234, "0.00E+00"), "1.23E-04");
}

TEST(NumberFormatScientific, MantissaRoundsOnFifteenDigitView) {
  // Exact expansion 6.66389990427709118...E-219 (BESSELJ(0.5,100)); Excel shows ...709.
  EXPECT_EQ(Render(6.6638999042770912e-219, "0.00000000000000E+00"), "6.66389990427709E-219");
  EXPECT_EQ(Render(6.6638999042770912e+219, "0.00000000000000E+00"), "6.66389990427709E+219");
  // 0x1.641fea514781fp-5 = 0.0434722496522541509...: the 15-digit view ends ...542 (BESSELJ(10,1)).
  EXPECT_EQ(Render(0x1.641fea514781fp-5, "0.00000000000000E+00"), "4.34722496522542E-02");
}

TEST(NumberFormatScientific, ExcelMantissaNormalizationAndStoredDisplayParity) {
  struct Case {
    double value;
    const char* format;
    const char* expected;
  };
  const Case cases[] = {
      {9.999, "0.00E+00", "1.00E+01"},
      {-9.999, "0.00E+00", "-1.00E+01"},
      {999.999, "##0.00E+00", "1.00E+03"},
      {12345.0, "00.00E+00", "01.23E+04"},
      {12345.0, "##0.00E+00", "12.35E+03"},
      {0.012345, "##0.00E+00", "12.35E-03"},
      {12345.0, "###.00E+00", "12.35E+03"},
      {0.0012345, "#.00E+00", "1.23E-03"},
      {1234.0, "00.00E+00", "12.34E+02"},
      {1234.0, "000.00E+00", "001.23E+03"},
      {1234.0, "##00.00E+00", "1234.00E+00"},
      {12345.0, "?0.00E+00", " 1.23E+04"},
      {12345.0, "??0.00E+00", " 12.35E+03"},
      {1.0, "0.##E+00", "1.E+00"},
      {1.23, "\"USD \"0.00E+00\" end\"", "USD 1.23E+00 end"},
  };
  for (const Case& test_case : cases) {
    std::string out;
    EXPECT_EQ(apply_format(test_case.value, test_case.format, out), FormatStatus::kOk) << test_case.format;
    EXPECT_EQ(out, test_case.expected) << test_case.format;

    const auto display =
        format_value_for_display(Value::number(test_case.value), test_case.format, false, mac_365_ja_jp_profile());
    EXPECT_EQ(display.status, DisplayStatus::kOk) << test_case.format;
    EXPECT_EQ(display.text, test_case.expected) << test_case.format;
  }
}

TEST(NumberFormatScientific, OptionalFractionPlaceholdersTrimOnlyOptionalDigits) {
  EXPECT_EQ(Render(1.201, "0.#0"), "1.20");
  EXPECT_EQ(Render(1.201, "0.0#"), "1.2");
}

TEST(NumberFormatNumeric, RepeatedPointsAndInterleavedLiteralsRemainStable) {
  EXPECT_EQ(Render(1.2345, "0.00.00"), "1.23.45");
  EXPECT_EQ(Render(1.23995, "0.00.00"), "1.24.00");
  EXPECT_EQ(Render(1.2345, "0.00\"x\"00"), "1.23x45");
}

TEST(NumberFormatSections, NumericAndTextPlaceholderIsInvalid) {
  for (const char* format : {"0 @", "0.00@", "yyyy@", "General@", "0.00E+00@"}) {
    std::string out = "prefix";
    EXPECT_EQ(apply_format(5.0, format, out), FormatStatus::kValueError) << format;
    EXPECT_EQ(out, "prefix") << format;

    const auto display = format_value_for_display(Value::number(5.0), format, false, mac_365_ja_jp_profile());
    EXPECT_EQ(display.status, DisplayStatus::kInvalidFormat) << format;
    EXPECT_EQ(display.text, "5") << format;
  }
}

TEST(NumberFormatSections, RepeatedPercentAndScientificPercentAreInvalid) {
  for (const char* format : {"0%%", "0.00E+00%"}) {
    std::string out = "prefix";
    EXPECT_EQ(apply_format(5.0, format, out), FormatStatus::kValueError) << format;
    EXPECT_EQ(out, "prefix") << format;

    const auto display = format_value_for_display(Value::number(5.0), format, false, mac_365_ja_jp_profile());
    EXPECT_EQ(display.status, DisplayStatus::kInvalidFormat) << format;
    EXPECT_EQ(display.text, "5") << format;
  }
}

// ---------------------------------------------------------------------------
// Literal passthrough / escapes / quoted text
// ---------------------------------------------------------------------------

TEST(NumberFormatLiteral, SuffixJapaneseYen) {
  // `円` is 3 UTF-8 bytes; the engine copies them verbatim.
  EXPECT_EQ(Render(123.0, "0円"), "123円");
}

TEST(NumberFormatLiteral, QuotedText) {
  EXPECT_EQ(Render(7.0, "\"items: \"0"), "items: 7");
}

TEST(NumberFormatLiteral, BackslashEscape) {
  EXPECT_EQ(Render(10.0, "\\$0"), "$10");
}

TEST(NumberFormatLiteral, BangEscape) {
  EXPECT_EQ(Render(10.0, "!@0"), "@10");
}

TEST(NumberFormatLiteral, IncompleteSyntaxReturnsErrorWithoutAppending) {
  const eval::ScopedEvalProfile profile_scope(mac_365_ja_jp_profile());
  for (const char* code : {"0!", "0\\", "0_", "0*", "0\"open", "[h", "[$-411", "@!", "@\\", "@_", "@*", "@\"open"}) {
    SCOPED_TRACE(code);
    std::string out = "prefix";
    EXPECT_EQ(apply_format(12.0, code, out), FormatStatus::kValueError);
    EXPECT_EQ(out, "prefix");
    EXPECT_EQ(apply_text_format("hello", code, out), FormatStatus::kValueError);
    EXPECT_EQ(out, "prefix");
    const auto number_display = format_value_for_display(Value::number(12), code, false, mac_365_ja_jp_profile());
    EXPECT_EQ(number_display.status, DisplayStatus::kInvalidFormat);
    EXPECT_EQ(number_display.text, "12");
    const auto text_display = format_value_for_display(Value::text("hello"), code, false, mac_365_ja_jp_profile());
    EXPECT_EQ(text_display.status, DisplayStatus::kInvalidFormat);
    EXPECT_EQ(text_display.text, "hello");
  }
}

TEST(NumberFormatLiteral, CompleteEscapesAndDelimitersRemainValid) {
  EXPECT_EQ(Render(12, "0\\!"), "12!");
  EXPECT_EQ(Render(12, "0!x"), "12x");
  EXPECT_EQ(Render(12, "0\"open\""), "12open");
  std::string out;
  EXPECT_EQ(apply_text_format("hello", "@\\!", out), FormatStatus::kOk);
  EXPECT_EQ(out, "hello!");
}

// Mac Excel 16.111.3 (ja-JP) accepts the syntax-bearing full-width forms
// below. The normalizer intentionally folds only those forms outside opaque
// quoted/escaped payloads; a full-width A remains a literal.
TEST(NumberFormatJaJpFullWidth, NumericPlaceholdersAndPunctuation) {
  EXPECT_EQ(Render(5.0, "０.００"), "5.00");
  EXPECT_EQ(Render(5.0, "１0"), "15");
  EXPECT_EQ(Render(5.0, "０１"), "51");
  EXPECT_EQ(Render(5.0, "＃0"), "5");
  EXPECT_EQ(Render(5.0, "？0"), " 5");
  EXPECT_EQ(Render(5.0, "０％"), "500%");
  EXPECT_EQ(Render(1234.0, "＃，＃＃０"), "1,234");
  EXPECT_EQ(Render(5.0, "Ａ0"), "Ａ5");
}

TEST(NumberFormatJaJpFullWidth, SectionsAndBracketOperators) {
  EXPECT_EQ(Render(5.0, "０．０；(０．０)"), "5.0");
  EXPECT_EQ(Render(-5.0, "０．０；(０．０)"), "(5.0)");
  EXPECT_EQ(Render(5.0, "［＞１］０；０"), "5");
  EXPECT_EQ(Render(0.5, "０．００；［＜１］０"), "0.50");
}

TEST(NumberFormatJaJpFullWidth, DBNumDirective) {
  // Full-width DBNum spelling is syntax inside a bracket directive. DBNum3
  // emits full-width Arabic digits in the existing ja-JP renderer.
  EXPECT_EQ(Render(123.0, "［ＤＢＮｕｍ３］０"), "１２３");
}

TEST(NumberFormatJaJpFullWidth, EscapesQuotesAndMultibytePayloads) {
  EXPECT_EQ(Render(5.0, "\"＃０\"0"), "＃０5");
  EXPECT_EQ(Render(5.0, "\\円0"), "円5");
  EXPECT_EQ(Render(5.0, "＼０"), "０");
  EXPECT_EQ(Render(5.0, "＿円0"), " 5");
  // A wide fill character is no valid ja-JP TEXT() format.
  const eval::ScopedEvalProfile profile_scope(mac_365_ja_jp_profile());
  std::string wide_fill;
  EXPECT_EQ(apply_format(5.0, "＊円0", wide_fill), FormatStatus::kValueError);
}

TEST(NumberFormatJaJpFullWidth, ScientificAndMalformedUtf8) {
  EXPECT_EQ(Render(12345.0, "０．００Ｅ＋００"), "1.23E+04");
  EXPECT_EQ(Render(0.0001234, "０．００Ｅ－００"), "1.23E-04");

  std::string malformed;
  malformed.push_back(static_cast<char>(0xC3));
  malformed.push_back('0');
  std::string out;
  EXPECT_EQ(apply_format(5.0, malformed, out), FormatStatus::kOk);
  ASSERT_EQ(out.size(), 2U);
  EXPECT_EQ(static_cast<unsigned char>(out[0]), 0xC3U);
  EXPECT_EQ(out[1], '5');
}

// Note: per-digit-position literals (e.g. "000-0000" for phone number
// rendering) are not supported by the current engine, which emits the
// integer block as a single run. Revisit if the oracle trips this shape.

// ---------------------------------------------------------------------------
// Section separators
// ---------------------------------------------------------------------------

TEST(NumberFormatSections, TwoSectionsNegative) {
  EXPECT_EQ(Render(-5.0, "0.00;(0.00)"), "(5.00)");
}

TEST(NumberFormatSections, TwoSectionsPositive) {
  EXPECT_EQ(Render(5.0, "0.00;(0.00)"), "5.00");
}

TEST(NumberFormatSections, TwoSectionsZero) {
  EXPECT_EQ(Render(0.0, "0.00;(0.00)"), "0.00");
}

TEST(NumberFormatSections, ThreeSectionsZero) {
  EXPECT_EQ(Render(0.0, "0.00;(0.00);\"zero\""), "zero");
}

TEST(NumberFormatSections, FourSectionsNumericValueUsesFirst) {
  // With a numeric value and four sections, the text section is not used.
  EXPECT_EQ(Render(1.0, "0.0;(0.0);\"z\";@"), "1.0");
}

TEST(NumberFormatSections, TextSectionIsReachableThroughPublicFormatter) {
  std::string out;
  EXPECT_EQ(apply_text_format("abc", "0.0;(0.0);\"z\";\"text: \"@", out), FormatStatus::kOk);
  EXPECT_EQ(out, "text: abc");
}

TEST(NumberFormatSections, UnderscoreSkipConsumesWholeMultibyteScalar) {
  const eval::ScopedEvalProfile profile_scope(mac_365_ja_jp_profile());
  const struct {
    const char* format;
    const char* expected;
  } cases[] = {{"_\xEF\xBC\x88@", " ab"}, {"_\xC3\xA9@", " ab"}, {"_\xE3\x81\x82@_\xE3\x81\x82", " ab "}};
  for (const auto& c : cases) {
    std::string out;
    EXPECT_EQ(apply_text_format("ab", c.format, out), FormatStatus::kOk) << c.format;
    EXPECT_EQ(out, c.expected) << c.format;
  }
}

TEST(NumberFormatSections, TextSectionFillIsSkipped) {
  const eval::ScopedEvalProfile profile_scope(mac_365_ja_jp_profile());
  for (const char* format : {"*x@", "@*-", "@*\xC3\xA9", "@*\xE2\x82\xAC", "@*\xEF\xBD\xB1", "@*\xEF\xBF\xA5"}) {
    std::string out;
    EXPECT_EQ(apply_text_format("ab", format, out), FormatStatus::kOk) << format;
    EXPECT_EQ(out, "ab") << format;
  }
  std::string out;
  EXPECT_EQ(apply_text_format("ab", "@*", out), FormatStatus::kValueError);
}

TEST(NumberFormatSections, WideFillCharacterIsInvalidInTextButNotInStoredDisplay) {
  const eval::ScopedEvalProfile profile_scope(mac_365_ja_jp_profile());
  std::string out;
  EXPECT_EQ(apply_text_format("ab", "@*\xE3\x81\x82", out), FormatStatus::kValueError);
  for (const char* format : {"0*\xE3\x81\x82",
                             "*\xE3\x81\x82"
                             "0",
                             "0;-0*\xE3\x81\x82"}) {
    out.clear();
    EXPECT_EQ(apply_format(5.0, format, out), FormatStatus::kValueError) << format;
  }
  out.clear();
  EXPECT_EQ(apply_format(-5.0, "0;-0*\xE3\x81\x82", out), FormatStatus::kValueError);
  // A stored cell code renders; the fill has no width to occupy.
  out.clear();
  EXPECT_EQ(apply_format(5.0, "0*\xE3\x81\x82", out, false, FormatDialect::kStored), FormatStatus::kOk);
  EXPECT_EQ(out, "5");
}

// Outside ja-JP, ko-KR, zh-CN and zh-TW, TEXT drops a wide fill as it drops any other.
TEST(NumberFormatSections, TextDropsAWideFillOutsideTheEastAsianLocales) {
  for (const ExcelLocale locale : {ExcelLocale::kEsMX, ExcelLocale::kDeDE}) {
    const eval::ScopedEvalProfile profile_scope(ExcelProfile{ExcelHost::kMac365, locale});
    std::string out;
    EXPECT_EQ(apply_text_format("ab", "@*\xE3\x81\x82", out), FormatStatus::kOk);
    EXPECT_EQ(out, "ab");
    for (const char* format : {"0*\xE3\x81\x82",
                               "*\xE3\x81\x82"
                               "0",
                               "\xEF\xBC\x8A\xE5\x86\x86"
                               "0"}) {
      out.clear();
      EXPECT_EQ(apply_format(5.0, format, out), FormatStatus::kOk) << format;
      EXPECT_EQ(out, "5") << format;
    }
    out.clear();
    EXPECT_EQ(apply_format(-5.0, "0;-0*\xE3\x81\x82", out), FormatStatus::kOk);
    EXPECT_EQ(out, "-5");
  }
}

TEST(NumberFormatSections, KoreanTextRefusesAWideFill) {
  const eval::ScopedEvalProfile profile_scope(ExcelProfile{ExcelHost::kMac365, ExcelLocale::kKoKR});
  std::string out;
  EXPECT_EQ(apply_text_format("ab", "@*\xE3\x81\x82", out), FormatStatus::kValueError);
  EXPECT_EQ(apply_format(5.0,
                         "\xEF\xBC\x8A\xE5\x86\x86"
                         "0",
                         out),
            FormatStatus::kValueError);
}

TEST(NumberFormatSections, EmptyTextTakesTheTextSection) {
  std::string out;
  EXPECT_EQ(apply_text_format("", "0;0;0;\"<\"@\">\"", out), FormatStatus::kOk);
  EXPECT_EQ(out, "<>");
}

TEST(NumberFormatSections, TextWithoutATextSectionIsUnchanged) {
  std::string out;
  EXPECT_EQ(apply_text_format("abc", "0.00", out), FormatStatus::kOk);
  EXPECT_EQ(out, "abc");
}

// ---------------------------------------------------------------------------
// Bracketed specifiers: named colours tolerated, locale-currency discarded,
// unknown qualifiers rejected.
// ---------------------------------------------------------------------------

TEST(NumberFormatBracketed, NamedColorSilentlyDropped) {
  // Excel discards a colour qualifier in TEXT and formats the value with the
  // rest of the section. All eight ja-JP names are recognised.
  EXPECT_EQ(Render(5.0, "[黒]0.00"), "5.00");
  EXPECT_EQ(Render(5.0, "[青]0.00"), "5.00");
  EXPECT_EQ(Render(5.0, "[水]0.00"), "5.00");
  EXPECT_EQ(Render(5.0, "[緑]0.00"), "5.00");
  EXPECT_EQ(Render(5.0, "[紫]0.00"), "5.00");
  EXPECT_EQ(Render(5.0, "[赤]0.00"), "5.00");
  EXPECT_EQ(Render(5.0, "[白]0.00"), "5.00");
  EXPECT_EQ(Render(5.0, "[黄]0.00"), "5.00");
}

TEST(NumberFormatBracketed, EnglishColorNameIsValueError) {
  // A format string is read in the UI locale, so the English spellings are
  // not colours under the ja-JP profile and fall through to the
  // invalid-bracket path. Excel answers #VALUE! for all of them.
  const eval::ScopedEvalProfile profile_scope(mac_365_ja_jp_profile());
  std::string out;
  EXPECT_EQ(apply_format(5.0, "[Red]0.00", out), FormatStatus::kValueError);
  EXPECT_EQ(apply_format(5.0, "[Blue]0.00", out), FormatStatus::kValueError);
  EXPECT_EQ(apply_format(5.0, "[green]0.00", out), FormatStatus::kValueError);
  EXPECT_EQ(apply_format(5.0, "[Color12]0.00", out), FormatStatus::kValueError);
}

TEST(NumberFormatBracketed, StoredDialectTakesEnglishColorNames) {
  // A stored cell format spells colours in English, case-insensitively, and
  // the ja-JP names are not colours there.
  std::string out;
  for (const char* code : {"[Black]0.00", "[Blue]0.00", "[Cyan]0.00", "[Green]0.00", "[Magenta]0.00", "[Red]0.00",
                           "[White]0.00", "[Yellow]0.00", "[red]0.00", "[Color1]0.00", "[Color56]0.00"}) {
    out.clear();
    EXPECT_EQ(apply_format(5.0, code, out, false, FormatDialect::kStored), FormatStatus::kOk) << code;
    EXPECT_EQ(out, "5.00") << code;
  }
  EXPECT_EQ(apply_format(5.0, "[Color57]0.00", out, false, FormatDialect::kStored), FormatStatus::kValueError);
  EXPECT_EQ(apply_format(5.0, "[\xE8\xB5\xA4]0.00", out, false, FormatDialect::kStored),  // [赤]
            FormatStatus::kValueError);
}

TEST(NumberFormatBracketed, NegativeSectionColorFollowsTheDialect) {
  const eval::ScopedEvalProfile profile_scope(mac_365_ja_jp_profile());
  EXPECT_TRUE(negative_section_has_color("0;[Red]0", FormatDialect::kStored));
  EXPECT_FALSE(negative_section_has_color("[Red]0;0", FormatDialect::kStored));
  EXPECT_TRUE(negative_section_has_color("[Color3]0", FormatDialect::kStored));
  EXPECT_FALSE(negative_section_has_color("0;[Red]0", FormatDialect::kLocalized));
  EXPECT_TRUE(negative_section_has_color("0;[\xE8\xB5\xA4]0", FormatDialect::kLocalized));
}

TEST(NumberFormatBracketed, ColorNameMatchesAsAPrefix) {
  // Anything trailing the name inside the same bracket is ignored, which is
  // how `[水色]` and `[黄色]` come to be accepted.
  EXPECT_EQ(Render(5.0, "[水色]0.00"), "5.00");
  EXPECT_EQ(Render(5.0, "[黄色]0.00"), "5.00");
  EXPECT_EQ(Render(5.0, "[赤abc]0.00"), "5.00");
  EXPECT_EQ(Render(5.0, "[赤 ]0.00"), "5.00");
}

TEST(NumberFormatBracketed, LeadingBlankBeforeColorNameIsValueError) {
  // Trailing bytes are ignored but leading ones are not.
  std::string out;
  EXPECT_EQ(apply_format(5.0, "[ 赤]0.00", out), FormatStatus::kValueError);
  EXPECT_EQ(apply_format(5.0, "[　赤]0.00", out), FormatStatus::kValueError);
}

TEST(NumberFormatBracketed, IndexedColorSilentlyDropped) {
  // `[色N]` for N in 1..56 is dropped the same way a name is.
  EXPECT_EQ(Render(5.0, "[色1]0.00"), "5.00");
  EXPECT_EQ(Render(5.0, "[色12]0.00"), "5.00");
  EXPECT_EQ(Render(5.0, "[色56]0.00"), "5.00");
  // Blanks between `色` and the index are allowed, leading zeros are fine,
  // and the digits may be full-width.
  EXPECT_EQ(Render(5.0, "[色 1]0.00"), "5.00");
  EXPECT_EQ(Render(5.0, "[色001]0.00"), "5.00");
  EXPECT_EQ(Render(5.0, "[色１]0.00"), "5.00");
  EXPECT_EQ(Render(5.0, "[色５６]0.00"), "5.00");
  // The index too matches as a prefix.
  EXPECT_EQ(Render(5.0, "[色1x]0.00"), "5.00");
  EXPECT_EQ(Render(5.0, "[色1.0]0.00"), "5.00");
}

TEST(NumberFormatBracketed, IndexedColorOutOfRangeIsValueError) {
  std::string out;
  EXPECT_EQ(apply_format(5.0, "[色57]0.00", out), FormatStatus::kValueError);
  EXPECT_EQ(apply_format(5.0, "[色０]0.00", out), FormatStatus::kValueError);
  EXPECT_EQ(apply_format(5.0, "[色00]0.00", out), FormatStatus::kValueError);
  // The digit run is greedy, so this is index 12345 rather than index 1 with
  // `2345` trailing.
  EXPECT_EQ(apply_format(5.0, "[色12345]0.00", out), FormatStatus::kValueError);
}

TEST(NumberFormatBracketed, IndexedColorWithoutAnIndexIsValueError) {
  std::string out;
  EXPECT_EQ(apply_format(5.0, "[色]0.00", out), FormatStatus::kValueError);
  EXPECT_EQ(apply_format(5.0, "[色x]0.00", out), FormatStatus::kValueError);
  EXPECT_EQ(apply_format(5.0, "[色-1]0.00", out), FormatStatus::kValueError);
}

TEST(NumberFormatBracketed, SecondColorInOneSectionIsValueError) {
  // Either bracket alone is inert, but a section carries at most one colour.
  const eval::ScopedEvalProfile profile_scope(mac_365_ja_jp_profile());
  std::string out;
  EXPECT_EQ(apply_format(5.0, "[赤][青]0.00", out), FormatStatus::kValueError);
  // One per section is still fine when the sections differ.
  EXPECT_EQ(Render(-5.0, "0.00;[赤]0.00"), "5.00");
}

TEST(NumberFormatBracketed, ColorCombinesWithOtherDirectives) {
  // A colour does not consume the section's one conditional predicate, and
  // it may sit anywhere in the section.
  EXPECT_EQ(Render(5.0, "[赤][>1]0.00"), "5.00");
  EXPECT_EQ(Render(5.0, "0.00[赤]"), "5.00");
}

TEST(NumberFormatBracketed, ConditionalGtMatch) {
  // `[>100]` predicate holds for 1500: section 0 renders.
  EXPECT_EQ(Render(1500.0, "[>1000]#,##0\\K;0"), "1,500K");
}

TEST(NumberFormatBracketed, ConditionalGtNoMatchFallsThrough) {
  // `[>1000]` fails for 500: section 1 (the `0` arm) renders.
  EXPECT_EQ(Render(500.0, "[>1000]#,##0\\K;0"), "500");
}

TEST(NumberFormatBracketed, ConditionalLeMatchesNegative) {
  // `[<=0]` predicate holds for 0 and for negatives; with a single section
  // the value is rendered verbatim (sign included).
  EXPECT_EQ(Render(-5.0, "[<=0]0.00;0.00"), "-5.00");
  EXPECT_EQ(Render(0.0, "[<=0]0.00;0.00"), "0.00");
}

TEST(NumberFormatBracketed, ConditionalLiteralMinusPreservesSignedPredicate) {
  // Excel keeps the negative sign selected by the value and also copies the
  // explicit literal minus from a matching conditional section.
  EXPECT_EQ(Render(-1.5, "[<=0]-0.00;0.00"), "--1.50");
  EXPECT_EQ(Render(-1.5, "[<0]-0.00;0.00"), "-1.50");
}

TEST(NumberFormatBracketed, ConditionalEqOperator) {
  // `[=42]` matches exactly the predicate value.
  EXPECT_EQ(Render(42.0, "[=42]\"yes\";\"no\""), "yes");
  EXPECT_EQ(Render(7.0, "[=42]\"yes\";\"no\""), "no");
}

TEST(NumberFormatBracketed, ConditionalNeOperator) {
  // `[<>0]` triggers when the value is non-zero.
  EXPECT_EQ(Render(7.0, "[<>0]\"nz\";\"zero\""), "nz");
  EXPECT_EQ(Render(0.0, "[<>0]\"nz\";\"zero\""), "zero");
}

TEST(NumberFormatBracketed, ConditionalInvalidNumberStillRejected) {
  // Predicate-shaped body with a non-numeric tail still surfaces #VALUE!.
  std::string out;
  EXPECT_EQ(apply_format(5.0, "[>abc]0.00", out), FormatStatus::kValueError);
}

TEST(NumberFormatBracketed, LocaleCurrencyDiscarded) {
  // `[$...]` locale-currency markers are accepted and silently dropped.
  EXPECT_EQ(Render(5.0, "[$-409]0.00"), "5.00");
}

// ---------------------------------------------------------------------------
// Underscore-skip `_X`: emits a single space placeholder.
// ---------------------------------------------------------------------------

TEST(NumberFormatUnderscoreSkip, AccountingParens) {
  // Classic accounting format; positive branch renders a trailing space so
  // the digits line up with the parenthesised negative branch.
  EXPECT_EQ(Render(1234.0, "#,##0_);(#,##0)"), "1,234 ");
  EXPECT_EQ(Render(-1234.0, "#,##0_);(#,##0)"), "(1,234)");
}

TEST(NumberFormatUnderscoreSkip, SpaceBeforeDigits) {
  // `_(` in front of digits reserves a leading space.
  EXPECT_EQ(Render(5.0, "_(0.00"), " 5.00");
}

TEST(NumberFormatUnderscoreSkip, LiteralTrailingUnderscoreRequiresEscape) {
  // Mac Excel 16.113.3 rejects a dangling `_`; an escaped underscore is literal.
  std::string out = "prefix";
  EXPECT_EQ(apply_format(5.0, "0_", out), FormatStatus::kValueError);
  EXPECT_EQ(out, "prefix");
  EXPECT_EQ(Render(5.0, "0\\_"), "5_");
}

// ---------------------------------------------------------------------------
// Empty format
// ---------------------------------------------------------------------------

TEST(NumberFormatEmpty, EmptyFormatYieldsEmpty) {
  std::string out;
  const FormatStatus s = apply_format(42.0, "", out);
  EXPECT_EQ(s, FormatStatus::kOk);
  EXPECT_EQ(out, "");
}

// ---------------------------------------------------------------------------
// `General` keyword -- 11-character-wide Excel default display.
// ---------------------------------------------------------------------------

TEST(NumberFormatGeneral, IntegerPositiveAndNegative) {
  // Whole numbers round-trip via the integer fast path: no decimal, sign
  // propagated by the outer walker.
  EXPECT_EQ(RenderEnUs(12.0, "General"), "12");
  EXPECT_EQ(RenderEnUs(-12.0, "General"), "-12");
  // Large-but-still-integral values skip scientific notation when they fit
  // within the fixed-width budget.
  EXPECT_EQ(RenderEnUs(1234567890.0, "General"), "1234567890");
}

TEST(NumberFormatGeneral, FractionTrimmedAndScientific) {
  // 1/3 prints 9 fractional digits (exactly what Mac Excel / IronCalc
  // goldens emit), with trailing zeros trimmed.
  EXPECT_EQ(RenderEnUs(1.0 / 3.0, "General"), "0.333333333");
  EXPECT_EQ(RenderEnUs(-1.0 / 3.0, "General"), "-0.333333333");
  // Large magnitudes switch to scientific with an exponent zero-padded to
  // two digits; trailing mantissa zeros still collapse.
  EXPECT_EQ(RenderEnUs(250000000000.0, "General"), "2.5E+11");
  EXPECT_EQ(RenderEnUs(123456789012.0, "General"), "1.23457E+11");
  EXPECT_EQ(RenderEnUs(-2.7e-18, "General"), "-2.7E-18");
}

TEST(NumberFormatGeneral, ExponentOf99BudgetsThreeDigits) {
  EXPECT_EQ(RenderEnUs(1.23456789012345E+98, "General"), "1.23457E+98");
  EXPECT_EQ(RenderEnUs(1.23456789012345E+99, "General"), "1.2346E+99");
  EXPECT_EQ(RenderEnUs(-1.23456789012345E+99, "General"), "-1.2346E+99");
  EXPECT_EQ(RenderEnUs(1.23456789012345E-99, "General"), "1.2346E-99");
  EXPECT_EQ(RenderEnUs(1.23456789012345E+100, "General"), "1.2346E+100");
}

TEST(NumberFormatGeneral, JaJpKeywordMatchesEnglishGeneral) {
  // ja-JP spells the built-in General format code "G/標準" (this is the
  // literal numFmtId=0 keyword Excel 365 ja-JP stores, not a translation
  // applied at render time). Must render identically to "General", not be
  // misread as an era-code token (a lone leading 'G' would otherwise scan
  // as `EraG`, a date token).
  EXPECT_EQ(Render(1234.0, "G/\xE6\xA8\x99\xE6\xBA\x96"), "1234");
  EXPECT_EQ(Render(1.0 / 3.0, "G/\xE6\xA8\x99\xE6\xBA\x96"), "0.333333333");
  EXPECT_EQ(RenderEnUs(1234.0, "General"), Render(1234.0, "G/\xE6\xA8\x99\xE6\xBA\x96"));
  // ja-JP rejects the English keyword (locale_tokens.text_general_english).
  const eval::ScopedEvalProfile profile_scope(mac_365_ja_jp_profile());
  std::string out;
  EXPECT_EQ(apply_format(1234.0, "General", out), FormatStatus::kValueError);
}

TEST(NumberFormatGeneral, JaJpKeywordHonoursDbNumQualifier) {
  // `[DBNumN]` spells General's integer part with place units, unlike a
  // digit-token format such as `[DBNum1]0`, which substitutes per digit
  // (locale_tokens.dbnum_general_ja_jp, text_format.text_dbnum1).
  EXPECT_EQ(Render(1234.0, "[DBNum1]G/\xE6\xA8\x99\xE6\xBA\x96"),
            "\xE5\x8D\x83\xE4\xBA\x8C\xE7\x99\xBE\xE4\xB8\x89\xE5\x8D\x81\xE5\x9B\x9B");  // 千二百三十四
  EXPECT_EQ(Render(1234.0, "[DBNum3]G/\xE6\xA8\x99\xE6\xBA\x96"),
            "\xE5\x8D\x83\xEF\xBC\x92\xE7\x99\xBE\xEF\xBC\x93\xE5\x8D\x81\xEF\xBC\x94");  // 千２百３十４
}

// ---------------------------------------------------------------------------
// `[$-...]` locale tags (locale_tokens.lcid_*).
// ---------------------------------------------------------------------------

constexpr double kMarch5th2024 = 45356.0;

FormatStatus StatusJaJp(double value, std::string_view format) {
  const eval::ScopedEvalProfile profile_scope(mac_365_ja_jp_profile());
  std::string out;
  return apply_format(value, format, out);
}

TEST(NumberFormatLocaleTag, LanguageSwitchesNamesAndEra) {
  EXPECT_EQ(Render(kMarch5th2024, "[$-411]mmmm dddd"), "3月 火曜日");
  EXPECT_EQ(Render(kMarch5th2024, "[$-407]mmmm ddd"), "März Di");
  EXPECT_EQ(Render(kMarch5th2024, "[$-JA-jp]mmmm"), "3月");
  EXPECT_EQ(Render(kMarch5th2024 + 0.55, "[$-412]h AM/PM"), "1 오후");
  EXPECT_EQ(Render(kMarch5th2024 + 0.55, "[$-C0A]h A/P"), "1 p.\u202Fm.");
  // A language other than Japanese turns the era letters into the year.
  EXPECT_EQ(Render(kMarch5th2024, "[$-409]e g"), "2024 ");
  EXPECT_EQ(Render(kMarch5th2024, "[$-411]ggge"), "令和6");
  // Unmodelled languages keep the profile's names.
  EXPECT_EQ(Render(kMarch5th2024, "[$-809]mmmm"), "March");
}

TEST(NumberFormatLocaleTag, CalendarsChangeTheYear) {
  EXPECT_EQ(Render(kMarch5th2024, "[$-30409]yyyy g"), "06 R");
  EXPECT_EQ(Render(kMarch5th2024, "[$-50412]yyyy yy"), "4357 57");
  EXPECT_EQ(Render(kMarch5th2024, "[$-7041E]yyyy b mmm"), "2567 67 มี.ค.");
  EXPECT_EQ(Render(kMarch5th2024, "[$-40404]yy mmmm"), "2024 三月");
  // Any tag makes `b` the Gregorian year; without one it is the Buddhist year.
  EXPECT_EQ(Render(kMarch5th2024, "[$-411]b"), "24");
  EXPECT_EQ(Render(kMarch5th2024, "b"), "67");
}

TEST(NumberFormatLocaleTag, GannenWritesTheFirstEraYear) {
  constexpr double kMay1st2019 = 43586.0;
  EXPECT_EQ(Render(kMay1st2019, "[$-ja-JP-x-gannen]ggge"), "令和元");
  EXPECT_EQ(Render(kMay1st2019, "[$-ja-JP-x-gannen]e"), "1");
}

TEST(NumberFormatLocaleTag, NumeralSystemsSubstituteEveryDigit) {
  EXPECT_EQ(Render(1234.5, "[$-D000000]#,##0.00"), "๑,๒๓๔.๕๐");
  EXPECT_EQ(Render(1234.5, "[$-D000000]0 \"12\""), "๑๒๓๕ 12");
  EXPECT_EQ(Render(100001.0, "[$-1B000000]G/標準"), "十万一");
  // A numeral-system General keeps the scientific form `[DBNum1]` expands.
  EXPECT_EQ(Render(1000000000001.0, "[$-1B000000]G/標準"), "一E+一二");
  // The first section's tag governs the other sections.
  EXPECT_EQ(Render(-7.0, "[$-2000000]0;(0)"), "(٧)");
  EXPECT_EQ(Render(-7.0, "0;[$-2000000](0)"), "(7)");
}

TEST(NumberFormatLocaleTag, SystemDateAndTime) {
  EXPECT_EQ(Render(kMarch5th2024 + 0.5, "[$-F800]"), "2024年3月5日 火曜日");
  EXPECT_EQ(Render(kMarch5th2024 + 0.5, "[$-x-sysdate]dddd"), "2024年3月5日 火曜日");
  EXPECT_EQ(Render(0.5, "[$-F400]"), "12:00:00");
  // Below zero there is no date, as for any date format.
  EXPECT_EQ(StatusJaJp(-1.0, "[$-F800]"), FormatStatus::kOverflow);
  EXPECT_EQ(StatusJaJp(-1.0, "[$-F400]"), FormatStatus::kOverflow);
  EXPECT_EQ(StatusJaJp(-1.0, "yyyy/m/d"), FormatStatus::kOverflow);
}

std::string RenderWinJaJp(double value, std::string_view format) {
  const eval::ScopedEvalProfile profile_scope(win_365_ja_jp_profile());
  std::string out;
  const FormatStatus s = apply_format(value, format, out);
  EXPECT_EQ(s, FormatStatus::kOk);
  return out;
}

TEST(NumberFormatLocaleTag, WindowsSpellsTagLanguagesItsOwnWay) {
  EXPECT_EQ(RenderWinJaJp(kMarch5th2024, "[$-411]mmmm mmm"), "3月 3");
  EXPECT_EQ(RenderWinJaJp(kMarch5th2024, "[$-ko]mmm ddd"), "3 화");
  EXPECT_EQ(RenderWinJaJp(kMarch5th2024, "[$-de]mmm"), "Mrz");
  EXPECT_EQ(RenderWinJaJp(kMarch5th2024, "[$-zh-Hant]mmmm mmm"), "三月 三月");
  EXPECT_EQ(RenderWinJaJp(kMarch5th2024, "[$-419]mmmm mmm"), "Март мар");
  EXPECT_EQ(RenderWinJaJp(kMarch5th2024, "[$-41E]dddd ddd"), "อังคาร อ.");
  EXPECT_EQ(RenderWinJaJp(kMarch5th2024, "[$-pt-BR-x-y]mmm ddd"), "mar ter");
  EXPECT_EQ(RenderWinJaJp(kMarch5th2024 + 0.6, "[$-40A]h AM/PM"), "2 PM");
  // The Japanese and Korean calendars bring their own language's names.
  EXPECT_EQ(RenderWinJaJp(kMarch5th2024 + 0.55, "[$-30409]mmmm dddd h AM/PM"), "3月 火曜日 1 PM");
  EXPECT_EQ(RenderWinJaJp(kMarch5th2024, "[$-50412]mmmm dddd"), "3월 화요일");
  EXPECT_EQ(Render(kMarch5th2024, "[$-50412]mmmm dddd"), "3月 火曜日");
  // The system long date carries no weekday.
  EXPECT_EQ(RenderWinJaJp(kMarch5th2024 + 0.5, "[$-F800]"), "2024年3月5日");
}

TEST(NumberFormatLocaleTag, RejectedSpecs) {
  EXPECT_EQ(StatusJaJp(kMarch5th2024, "[$-411][$-409]mmmm"), FormatStatus::kValueError);
  EXPECT_EQ(StatusJaJp(1.0, "[$-€-407]0"), FormatStatus::kValueError);
  EXPECT_EQ(StatusJaJp(1.0, "[$--411]0"), FormatStatus::kValueError);
  EXPECT_EQ(StatusJaJp(1.0, "[$-ja-JP,]0"), FormatStatus::kValueError);
  EXPECT_EQ(Render(1.5, "[$-ZZZ]0.0"), "1.5");
}

TEST(NumberFormatLocaleTag, TextSectionWritesTheSymbol) {
  const eval::ScopedEvalProfile profile_scope(mac_365_ja_jp_profile());
  std::string out;
  EXPECT_EQ(apply_text_format("txt", "[$JPY-411]@", out), FormatStatus::kOk);
  EXPECT_EQ(out, "JPYtxt");
  out.clear();
  // An unquoted digit other than 0 makes a text section invalid.
  EXPECT_EQ(apply_text_format("txt", "@ 9", out), FormatStatus::kValueError);
}

// ---------------------------------------------------------------------------
// Interleaved digit + literal positional rendering.
// ---------------------------------------------------------------------------

TEST(NumberFormatInterleavedDigits, DashSeparatedDigits) {
  // The eight `0` tokens consume the eight right-aligned digits of `12`,
  // leaving the interleaved `-` literals in their original positions.
  EXPECT_EQ(Render(12.0, "00-00-00-00"), "00-00-00-12");
  EXPECT_EQ(Render(12345678.0, "00-00-00-00"), "12-34-56-78");
}

// ---------------------------------------------------------------------------
// Signed-zero suppression.
// ---------------------------------------------------------------------------

TEST(NumberFormatSignedZero, TwoSectionAccountingZero) {
  // `0` is exactly zero; the positive section (including the `_)` trailing
  // space placeholder) must render, not the negative branch.
  EXPECT_EQ(Render(0.0, "#,##0_);(#,##0)"), "0 ");
  // `-0.0` is IEEE-754-signed zero: signbit is true, value is still zero.
  // The format must still pick the positive section.
  EXPECT_EQ(Render(-0.0, "#,##0_);(#,##0)"), "0 ");
  // A tiny negative value that rounds to zero under the format must also
  // strip the leading minus sign (Excel's "effective zero" rule).
  EXPECT_EQ(Render(-1.0 / 3.0, "0"), "0");
}

// ---------------------------------------------------------------------------
// Fraction format (`# ?/?`, `# ??/??`, ...).
// ---------------------------------------------------------------------------

TEST(NumberFormatFraction, ProperFractionZeroIntegerSuppressed) {
  // `# ?/?` with 0.5: integer 0 is suppressed by `#`, then a literal space,
  // numerator '1', '/', denominator '2'.
  EXPECT_EQ(Render(0.5, "# ?/?"), " 1/2");
}

TEST(NumberFormatFraction, MixedFractionWithIntegerOne) {
  // 1.5 -> "1 1/2": integer 1 emits, literal space, then 1/2.
  EXPECT_EQ(Render(1.5, "# ?/?"), "1 1/2");
}

TEST(NumberFormatFraction, WholeValueBlanksTheFractionComponent) {
  // An exact integer shows no 0/1 fraction, but the separator, numerator,
  // slash and denominator keep their width as blanks, and a zero integer is
  // shown even under `#` (Excel Range.Text).
  EXPECT_EQ(Render(2.0, "# ?/?"), "2    ");
  EXPECT_EQ(Render(-2.0, "# ?/?"), "-2    ");
  EXPECT_EQ(Render(0.0, "# ?/?"), "0    ");
  EXPECT_EQ(Render(1e-05, "# ?/?"), "0    ");
  EXPECT_EQ(Render(123456789012345678.0, "# ?/?"), "123456789012346000    ");
}

TEST(NumberFormatFraction, NegativeMixedFraction) {
  // -1.5 -> "-1 1/2": leading minus, then absolute-value rendering.
  EXPECT_EQ(Render(-1.5, "# ?/?"), "-1 1/2");
}

TEST(NumberFormatFraction, TwoDigitNumeratorDenominator) {
  // 0.123 with `# ??/??`. The last two-digit continued-fraction convergent
  // is 8/65 = 0.123076..., padded to 2-wide right-aligned with spaces.
  EXPECT_EQ(Render(0.123, "# ?\?/?\?"), "  8/65");
}

TEST(NumberFormatFraction, ZeroPadPlaceholderDigitZero) {
  // `0/0` (no `?`/`#`, only `0`): leading positions zero-pad rather than
  // space-pad. 0.5 with `# 0/0` -> the integer is 0 with `#` (suppressed),
  // then literal space, "1/2".
  EXPECT_EQ(Render(0.5, "# 0/0"), " 1/2");
}

TEST(NumberFormatFraction, ImproperFractionNoIntegerGroup) {
  // `?/?` (no leading integer group): the full magnitude becomes the
  // numerator/denominator search target. 0.5 -> "1/2" with no integer
  // group and no preceding space.
  EXPECT_EQ(Render(0.5, "?/?"), "1/2");
}

TEST(NumberFormatFraction, PercentScalingAppliesBeforeMixedFraction) {
  EXPECT_EQ(Render(0.0125, "# ?/?%"), "1 1/4%");
}

TEST(NumberFormatFraction, ScalingCommaIsInvalidForFractionFormats) {
  for (const char* format : {"# ?/?,", "# ?/?,\"K\""}) {
    std::string out = "prefix";
    EXPECT_EQ(apply_format(1234.5, format, out), FormatStatus::kValueError) << format;
    EXPECT_EQ(out, "prefix") << format;
  }
}

TEST(NumberFormatFraction, FixedDenominatorAndPlaceholderWidths) {
  EXPECT_EQ(Render(0.3, "# ?/8"), " 2/8");
  EXPECT_EQ(Render(1.3, "# ?/8"), "1 2/8");
  // A fraction that rounds up to a whole keeps the written denominator, as a whole value does.
  EXPECT_EQ(Render(1.9999, "# 0/8"), "2 0/8");
  EXPECT_EQ(Render(2.0, "# 0/8"), "2 0/8");
  EXPECT_EQ(Render(1.3, "?/8"), "10/8");
  EXPECT_EQ(Render(0.3, "# ?/16"), " 5/16");
  EXPECT_EQ(Render(0.5, "# ?/10"), " 5/10");
  EXPECT_EQ(Render(0.5,
                   "?"
                   "?/??"),
            " 1/2 ");
  EXPECT_EQ(Render(0.123,
                   "# ?/"
                   "??"),
            " 8/65");
  EXPECT_EQ(Render(0.123,
                   "# ??"
                   "/?"),
            "  1/8");
}

TEST(NumberFormatFraction, ImproperFractionExpandsBeyondPlaceholderWidth) {
  EXPECT_EQ(Render(12.5, "?/?"), "25/2");
  EXPECT_EQ(Render(1234.5, "?/?"), "2469/2");
  EXPECT_EQ(Render(1000000.125, "?/?"), "8000001/8");
  EXPECT_EQ(Render(0.00005,
                   "?/"
                   "?????"),
            "1/20000");
  const std::string tiny_expected = "0/1" + std::string(17, ' ');
  EXPECT_EQ(Render(std::ldexp(1.0, -64),
                   "?/"
                   "??????????????????"),
            tiny_expected);
  EXPECT_EQ(Render(std::numeric_limits<double>::denorm_min(),
                   "?/"
                   "??????????????????"),
            tiny_expected);
  const std::string max_expected = "179769313486232" + std::string(294, '0') + "/1";
  EXPECT_EQ(Render(std::numeric_limits<double>::max(), "?/?"), max_expected);
  std::string out = "prefix";
  EXPECT_EQ(apply_format(std::numeric_limits<double>::max(), "# ?/?%", out), FormatStatus::kOverflow);
  EXPECT_EQ(out, "prefix");
}

// Without an integer group a numerator that rounds to zero drops the minus; an integer group keeps it.
TEST(NumberFormatFraction, ZeroNumeratorSign) {
  for (const char* fmt : {"?/?", "#/#", "0/0"}) {
    EXPECT_EQ(Render(-1E-9, fmt), "0/1") << fmt;
  }
  EXPECT_EQ(Render(-1E-9, "?/8"), "0/8");
  EXPECT_EQ(Render(-0.01, "?/8"), "0/8");
  EXPECT_EQ(Render(-1E-9, "0/8"), "0/8");
  EXPECT_EQ(Render(-1E-9, "\"a\"?/?"), "a0/1");
  EXPECT_EQ(Render(-1E-9, "?/?%"), "0/1%");
  EXPECT_EQ(Render(-0.5, "?/?"), "-1/2");
  EXPECT_EQ(Render(-0.5, "?/8"), "-4/8");
  EXPECT_EQ(Render(-1E-9, "# ?/?"), "-0    ");
  // An empty integer group leaves no separator ahead of a zero numerator.
  EXPECT_EQ(Render(-1E-9, "# 0/8"), "-0/8");
  EXPECT_EQ(Render(-1E-9, "# 0/0"), "-0/1");
  EXPECT_EQ(Render(-1E-9, "# 00/00"), "-00/01");
  EXPECT_EQ(Render(0.0, "# 0/8"), "0/8");
  EXPECT_EQ(Render(1E-9, "# 0/8"), "0/8");
  EXPECT_EQ(Render(1E-9, "#,### 0/8"), "0/8");
  // A `?` or `0` integer group shows its zero there.
  EXPECT_EQ(Render(-1E-9, "? 0/8"), "-0 0/8");
  EXPECT_EQ(Render(-1E-9, "0 0/8"), "-0 0/8");
  EXPECT_EQ(Render(0.5, "? 0/8"), "  4/8");
}

TEST(NumberFormatFraction, GroupSeparatedIntegerPlaceholdersAllCount) {
  EXPECT_EQ(Render(0.5, "0,0 ?/?"), "00 1/2");
  EXPECT_EQ(RenderEnUs(0.5, "0,0 ?/?"), "00 1/2");
  EXPECT_EQ(Render(1234.5, "#,##0 ?/?"), "1,234 1/2");  // text_format.tf_grouped_integer_fraction
  EXPECT_EQ(RenderEnUs(1234.5, "#,##0 ?/?"), "1,234 1/2");
}

TEST(NumberFormatFraction, LiteralBetweenIntegerPlaceholdersPrintsInPlace) {
  EXPECT_EQ(Render(1234.5, "# ##0 ?/?"), "1 234 1/2");  // text_format.tf_fraction_space_inside_integer
  EXPECT_EQ(Render(1234.5, "#\xC2\xA0##0 ?/?"),
            "1\xC2\xA0"
            "234 1/2");  // text_format.tf_fraction_nbsp_inside_integer
}

TEST(NumberFormatScientific, SubnormalExponentIsTheNegatedIntegerGroup) {
  const double tiny = std::ldexp(1.0, -1024);  // subnormal above the flush-to-zero threshold
  EXPECT_EQ(Render(tiny, "0.00E+00"), "0.00E-01");
  EXPECT_EQ(RenderEnUs(tiny, "0.00E+00"), "0.00E-01");
  EXPECT_EQ(RenderEnUs(tiny, "000.0E+00"), "000.0E-03");
}

TEST(NumberFormatFraction, NearEqualApproximationsPreferSmallerDenominator) {
  // Mac Excel 16.113.3 chooses 1/8 at this Farey-neighbour boundary,
  // including the adjacent binary64 values represented by these literals.
  for (double value : {17.0 / 144.0, 0.11805555555555554, 0.11805555555555557}) {
    EXPECT_EQ(Render(value, "?/?"), "1/8") << value;
  }
}

TEST(NumberFormatFraction, CandidatesUseBinary64Arithmetic) {
  // A wider long double (WASM, x86-64 Linux) keeps 0.015 * 100 below 1.5
  // and picks 1/100 and 4/1000 here.
  EXPECT_EQ(Render(0.015, "?/100"), "2/100");
  EXPECT_EQ(Render(0.0045, "?/1000"), "5/1000");
}

TEST(NumberFormatFraction, TakesLastConvergentNeverSemiconvergent) {
  // Mac Excel 16.113.4 TEXT(): the last convergent of the binary64 continued
  // fraction that fits, even where a semiconvergent is closer (5/9, 2/9, 5/8).
  EXPECT_EQ(Render(0.56270833333, "?/?"), "4/7");
  EXPECT_EQ(Render(0.2360679775, "# ?/?"), " 1/4");
  EXPECT_EQ(Render(0.6125, "?/?"), "3/5");
  EXPECT_EQ(Render(0.7, "?/?"), "2/3");
  EXPECT_EQ(Render(0.016, "?\?/??"), " 1/62");
  EXPECT_EQ(Render(0.028, "?\?/??"), " 1/36");
  EXPECT_EQ(Render(0.032, "?\?/??"), " 1/31");
  EXPECT_EQ(Render(0.123456, "# ??\?/???"), "  10/81 ");
  EXPECT_EQ(Render(0.5627083, "# ??\?/???"), " 507/901");
  EXPECT_EQ(Render(45355.56270833333, "?/?"), "317489/7");
  EXPECT_EQ(Render(45355.56270833333, "# ?/?"), "45355 4/7");
}

TEST(NumberFormatFraction, VariableDenominatorSearchCapsAtSevenDigits) {
  const std::string format = "?/" + std::string(18, '?');
  EXPECT_EQ(Render(1.0 / 9999999.0, format), "1/9999999" + std::string(11, ' '));
  EXPECT_EQ(Render(1.0 / 10000000.0, format), "0/1" + std::string(17, ' '));
  EXPECT_EQ(Render(0.5000000000000001, format), "1/2" + std::string(17, ' '));
  EXPECT_EQ(Render(1e-16, format), "0/1" + std::string(17, ' '));
}

TEST(NumberFormatFraction, FirstReciprocalOutsidePlaceholderRangeRendersZero) {
  const std::string format = "?/" + std::string(6, '?');
  EXPECT_EQ(Render(1.0 / 999999.0, format), "1/999999");
  EXPECT_EQ(Render(1e-6, format), "0/1" + std::string(5, ' '));
  EXPECT_EQ(Render(0.09, "?/?"), "0/1");
  EXPECT_EQ(Render(0.1, "?/?"), "0/1");
  EXPECT_EQ(Render(0.11, "?/?"), "1/9");
  // Later continued-fraction boundaries still compare intermediate ratios.
  EXPECT_EQ(Render(0.3, "?/?"), "2/7");
}

TEST(NumberFormatFraction, ZeroAndOptionalPlaceholderControls) {
  EXPECT_EQ(Render(0.5, "00/00"), "01/02");
  EXPECT_EQ(Render(0.5, "##/##"), "1/2");
  EXPECT_EQ(Render(0.5, "# ?/0"), " 1/2");
  EXPECT_EQ(Render(0.8, "# ?/2"), "1    ");
  EXPECT_EQ(Render(0.75, "# ?/2"), "1    ");
  EXPECT_EQ(Render(0.3, "# ?/8%"), "30    %");
}

TEST(NumberFormatFraction, ZeroPrefixedFixedDenominatorsKeepLiteralWidth) {
  EXPECT_EQ(Render(0.5, "# ?/08"), " 4/0 ");
  EXPECT_EQ(Render(0.5, "# ?/008"), " 4/0  ");
  EXPECT_EQ(Render(0.5, "# ?/0010"), " 5/00  ");
  EXPECT_EQ(Render(0.5, "?/008"), "4/0  ");
  EXPECT_EQ(Render(0.75, "# ?/008"), " 6/0  ");
  EXPECT_EQ(Render(1.0, "# ?/008"), "1      ");
  // An all-zero denominator remains a variable placeholder run.
  EXPECT_EQ(Render(0.5, "# ?/000"), " 1/002");
  EXPECT_EQ(Render(0.5, "# ?/0?"), " 1/02");
  EXPECT_EQ(Render(0.5, "# ?/?0"), " 1/20");
}

TEST(NumberFormatFraction, QuotedAndEscapedSlashIsLiteral) {
  EXPECT_EQ(Render(0.5, "# ?\"/\"?"), "  /1");
  EXPECT_EQ(Render(0.5, "# ?\\/?"), "  /1");
}

TEST(NumberFormatFraction, QuotedAndEscapedFixedDenominatorIsInvalid) {
  for (const char* format : {"# ?/\"8\"", "# ?/\\8"}) {
    std::string out = "prefix";
    EXPECT_EQ(apply_format(0.5, format, out), FormatStatus::kValueError) << format;
    EXPECT_EQ(out, "prefix") << format;
  }
}

TEST(NumberFormatScale, CommaBeforeDecimalScalesIntegerSection) {
  EXPECT_EQ(Render(1234.5, "0,.00"), "1.23");
  EXPECT_EQ(Render(1234.5, "#,##0,.00"), "1.23");
  EXPECT_EQ(Render(1234.5, "0,,.00"), "0.00");
  // A comma between fractional placeholders is a passthrough separator, not
  // a trailing scale marker.
  EXPECT_EQ(Render(1.2345, "0.0,0"), "1.23");
}

TEST(TextFormatFractionRules, MatchesExcelValues) {
  struct Case {
    double value;
    const char* format;
    const char* expected;
  };
  const Case cases[] = {
      {0.5, "# #/#", "1/2"},
      {0.5, "0 1/8", "0 1/8"},
      {0.5, "# #/8", "4/8"},
      {0.5, "0 #/#", "0 1/2"},
      {0.5, "# 1/#", " 1/2"},
      {0.5, "0 2/4", "0 2/4"},
      {0.5, "# ##/##", "1/2"},
      {0.5, "? #/?", "  1/2"},
      {0.5, "# ?/8", " 4/8"},
      {0.5, "0 0/0", "0 1/2"},
      {0.5, "#/#", "1/2"},
      {0.5, "?/?", "1/2"},
      {0.5, "# #/##", "1/2"},
      {0.5, "0\" \"#/#", "0 1/2"},
      {0.5, "# 1/2", " 1/2"},
      {0.5, "#  #/#", "1/2"},
      {0.5, "0 1/8 x", "0 1/8 x"},
      {0.5, "# ?/?;-# ?/?", " 1/2"},
      {0.5, "# ?/?", " 1/2"},
      {0.5, "# \?\?/\?\?", "  1/2 "},
      {0.5, "0 ?/16", "0 8/16"},
      {0.5, "# ?/100", " 50/100"},
      {0.5, "\?\? ?/?", "   1/2"},
      {0.5, "# #/#%", "50%"},
      {0.5, "\"a\"# ?/?\"b\"", "a 1/2b"},
      {0.5, "0 12/34", "0 12/34"},
      {0.5, "#\\ #/#", "1/2"},
      {0.5, "# ##/#", "1/2"},
      {0.5, "# #/##0", "1/2"},
      {0.5, "00 00/00", "00 01/02"},
      {0, "0 1/8", "0"},
      {0, "# 1/#", "0"},
      {0, "0\" \"#/#", "0"},
      {0, "0 12/34", "0"},
      {1.5, "0 1/8", "1 1/8"},
      {1.5, "# ?/?;-# ?/?", "1 1/2"},
      {1.5, "# ?/?", "1 1/2"},
      {0.7, "0 2/4", "0 2/4"},
      {0.7, "# ##/##", "7/10"},
      {0.7, "# 1/2", " 1/2"},
      {0.7, "0 ?/16", "0 11/16"},
      {1.005, "0 2/4", "1"},
      {1.005, "# ##/##", "1"},
      {1.005, "?/?", "1/1"},
      {1.005, "#  #/#", "1"},
      {1.005, "0 1/8 x", "1 x"},
      {1.005, "0 ?/16", "1     "},
      {2.675, "# #/8", "2 5/8"},
      {2.675, "# ?/8", "2 5/8"},
      {2.675, "#  #/#", "2  2/3"},
      {2.675, "0 12/34", "2 12/34"},
      {100, "?/?", "100/1"},
      {100, "#  #/#", "100"},
      {100, "0 ?/16", "100     "},
      {100, "# ##/#", "100"},
      {100, "00 00/00", "100 00/01"},
      {12345.6789, "0 1/8", "12345 1/8"},
      {12345.6789, "# 1/2", "12345 1/2"},
      {12345.6789, "#  #/#", "12345  2/3"},
      {12345.6789, "\"a\"# ?/?\"b\"", "a12345 2/3b"},
      {12345.6789, "# ##/#", "12345 2/3"},
      {0.045, "0 2/4", "0"},
      {0.045, "# ##/##", "4/89"},
      {0.045, "0\" \"#/#", "0"},
      {0.045, "00 00/00", "00 04/89"},
      {59.9999, "0 2/4", "60"},
      {59.9999, "# #/##0", "60"},
      {0.125, "? #/?", "  1/8"},
      {0.125, "# 1/2", "0"},
      {0.125, "#  #/#", "1/8"},
      {0.125, "# #/##0", "1/8"},
      {3.75, "# ?/100", "3 75/100"},
      {-2.5, "# #/#", "-2 1/2"},
      {-2.5, "# ##/##", "-2 1/2"},
      {-2.5, "\"a\"# ?/?\"b\"", "-a2 1/2b"},
      {-2.5, "0 12/34", "-2 12/34"},
      {-2.5, "# #/##0", "-2 1/2"},
      {-0.5, "0 1/8 x", "-0 1/8 x"},
      {-0.5, "#\\ #/#", "-1/2"},
      {-0.5, "# #/##0", "-1/2"},
      {7.0625, "# ?/?", "7    "},
      {7.0625, "0 12/34", "7 12/34"},
      {0.99, "# 1/2", "1"},
      {0.99, "# ?/100", " 99/100"},
      {0.99, "0 12/34", "1"},
      {0.99, "00 00/00", "00 98/99"},
      {0.0625, "0 #/#", "0"},
      {0.0625, "0 2/4", "0"},
      {0.0625, "#  #/#", "0"},
      {0.0625, "#\\ #/#", "0"},
      {10.03125, "# ?/8", "10    "},
      {10.03125, "# 1/2", "10"},
      {10.03125, "# ?/?;-# ?/?", "10    "},
      {10.03125, "# #/#%", "1003 1/8%"},
      {2.9999, "# #/#", "3"},
      {2.9999, "# ##/##", "3"},
      {2.9999, "#/#", "3/1"},
      {2.9999, "# 1/2", "3"},
      {2.9999, "# ##/#", "3"},
  };
  for (const Case& c : cases) {
    EXPECT_EQ(Render(c.value, c.format), c.expected) << c.value << " " << c.format;
  }
}

TEST(TextFormatFractionRules, DecimalPointBeforeFractionIsInvalid) {
  const eval::ScopedEvalProfile profile_scope(mac_365_ja_jp_profile());
  std::string out;
  EXPECT_NE(apply_format(0.5, "0.0 ?/?", out), FormatStatus::kOk);
}

TEST(TextFormatGeneralRules, MatchesExcelValues) {
  struct Case {
    const char* text;
    const char* expected;
  };
  const Case cases[] = {
      {"1.23456e-05", "1.23456E-05"},
      {"1.234567e-05", "1.23457E-05"},
      {"1.234567e-05", "1.23457E-05"},
      {"1.2345678e-05", "1.23457E-05"},
      {"1.2345e-05", "0.000012345"},
      {"9.9999e-05", "0.000099999"},
      {"9.99999e-05", "9.99999E-05"},
      {"0.0001", "0.0001"},
      {"0.0001000001", "0.0001"},
      {"0.00010000001", "0.0001"},
      {"0.00012345678", "0.000123457"},
      {"0.000123456", "0.000123456"},
      {"9.999999e-05", "1E-04"},
      {"9.99999e-05", "9.99999E-05"},
      {"1e-05", "0.00001"},
      {"1.0000001e-05", "1E-05"},
      {"123456789.123", "123456789.1"},
      {"1234567890.12", "1234567890"},
      {"12345678901.5", "12345678902"},
      {"123456789012", "1.23457E+11"},
      {"99999999999.5", "1E+11"},
      {"999999999999", "1E+12"},
      {"1.23456e-06", "1.23456E-06"},
      {"1.234567e-06", "1.23457E-06"},
      {"1.23456e-07", "1.23456E-07"},
      {"1.234567e-07", "1.23457E-07"},
      {"1e-09", "0.000000001"},
      {"1.2345678e-09", "1.23457E-09"},
      {"1.23456789012e-10", "1.23457E-10"},
      {"123.456789012345", "123.456789"},
      {"1.23456789012345", "1.23456789"},
      {"0.123456789012345", "0.123456789"},
      {"0.0123456789012345", "0.012345679"},
      {"0.00123456789012345", "0.001234568"},
      {"0.000123456789012", "0.000123457"},
      {"1.5e-100", "1.5E-100"},
      {"1.23456789e-100", "1.2346E-100"},
      {"1.5e-308", "0"},
  };
  for (const Case& c : cases) {
    const double value = std::strtod(c.text, nullptr);
    EXPECT_EQ(Render(value, "@"), c.expected) << c.text;
    if (std::string_view(c.expected) != "0") {
      EXPECT_EQ(Render(-value, "@"), std::string("-") + c.expected) << c.text;
    }
  }
}

// The parse of the previous format is reused only for the same text, dialect and profile.
TEST(NumberFormatParseReuse, KeyedOnTextDialectAndProfile) {
  const ExcelProfile de{ExcelHost::kMac365, ExcelLocale::kDeDE};
  const auto render = [](ExcelProfile profile, FormatDialect dialect, std::string_view format) {
    const eval::ScopedEvalProfile scope(profile);
    std::string out;
    EXPECT_EQ(apply_format(1234.5, format, out, false, dialect), FormatStatus::kOk);
    return out;
  };
  for (int round = 0; round < 3; ++round) {
    EXPECT_EQ(render(de, FormatDialect::kLocalized, "#.##0,00"), "1.234,50");
    EXPECT_EQ(render(de, FormatDialect::kLocalized, "#.##0,00"), "1.234,50");
    EXPECT_EQ(render(mac_365_en_us_profile(), FormatDialect::kLocalized, "#,##0.00"), "1,234.50");
    EXPECT_EQ(render(de, FormatDialect::kStored, "#,##0.00"), "1.234,50");
    EXPECT_EQ(render(mac_365_en_us_profile(), FormatDialect::kStored, "#,##0.00"), "1,234.50");
    EXPECT_EQ(render(mac_365_en_us_profile(), FormatDialect::kLocalized, "0.0"), "1234.5");
    EXPECT_EQ(render(mac_365_en_us_profile(), FormatDialect::kLocalized, "0.00"), "1234.50");
    EXPECT_EQ(render(mac_365_en_us_profile(), FormatDialect::kLocalized, "0.0"), "1234.5");
  }
}

// A stored date code's `/` draws the locale's date separator and its `.` draws itself; a TEXT() argument is unchanged.
TEST(NumberFormatStoredDate, SeparatorsFollowTheLocale) {
  const auto render = [](ExcelLocale locale, double value, std::string_view format, FormatDialect dialect) {
    const eval::ScopedEvalProfile scope(ExcelProfile{ExcelHost::kMac365, locale});
    std::string out;
    EXPECT_EQ(apply_format(value, format, out, false, dialect), FormatStatus::kOk) << format;
    return out;
  };
  struct Case {
    ExcelLocale locale;
    const char* format;
    const char* expected;
  };
  const Case cases[] = {
      {ExcelLocale::kDeDE, "yyyy/m/d", "2024.3.5"},
      {ExcelLocale::kDeDE, "m/d/yy h:mm", "3.5.24 6:00"},
      {ExcelLocale::kDeDE, "dd.mm.yy", "05.03.24"},
      {ExcelLocale::kDeDE, "dd. mmm yy", "05. Mär 24"},
      {ExcelLocale::kDeDE, "[$-411]ge.m.d", "R6.3.5"},
      {ExcelLocale::kFrFR, "yyyy.m.d", "2024.3.5"},
      {ExcelLocale::kFrFR, "d.mmm.yy", "5.mars.24"},
      {ExcelLocale::kKoKR, "dd/mm/yyyy", "05.03.2024"},
      {ExcelLocale::kKoKR, "m/d", "3.5"},
      {ExcelLocale::kRuRU, "yy/mm/dd", "24.03.05"},
      {ExcelLocale::kNlNL, "yy/mm/dd", "24-03-05"},
      {ExcelLocale::kNlNL, "yy.mm.dd", "24.03.05"},
      {ExcelLocale::kJaJP, "yyyy/m/d", "2024/3/5"},
      {ExcelLocale::kEnUS, "m/d/yy h:mm", "3/5/24 6:00"},
  };
  for (const Case& c : cases) {
    EXPECT_EQ(render(c.locale, 45356.25, c.format, FormatDialect::kStored), c.expected) << c.format;
  }
  // A point before fraction digits stays the decimal separator; a bare trailing one draws itself.
  EXPECT_EQ(render(ExcelLocale::kDeDE, 45356.25001736111, "h:mm:ss.00", FormatDialect::kStored), "6:00:01,50");
  EXPECT_EQ(render(ExcelLocale::kDeDE, 45356.25001157408, "h:mm:ss.", FormatDialect::kStored), "6:00:01.");
  EXPECT_EQ(render(ExcelLocale::kKoKR, 45366.0, "yyyy/m/d", FormatDialect::kLocalized), "2024/3/15");
}

TEST(NumberFormatNoIntegerPlaceholder, TheIntegerPartIsWrittenWhole) {
  struct Case {
    double value;
    const char* format;
    const char* expected;
  };
  const Case cases[] = {{12.3, ".00", "12.30"}, {-12.3, ".00", "-12.30"}, {0.5, ".00", ".50"},
                        {0.0, ".00", ".00"},    {1.234, ".0%", "123.4%"}, {12.3, "\"x\".0", "x12.3"}};
  for (const Case& c : cases) {
    std::string out;
    EXPECT_EQ(apply_format(c.value, c.format, out), FormatStatus::kOk) << c.format;
    EXPECT_EQ(out, c.expected) << c.format;
  }
}

// The double log10 of a value just under a power of ten reads as that power; the decimal exponent does not.
TEST(NumberFormatDecimalExponent, AValueUnderAPowerOfTenKeepsItsLastDigits) {
  const std::pair<double, const char*> cases[] = {{9999999999999.99, "#,##0.00"}, {999999999.999999, "0.000000"}};
  const char* const expected[] = {"9,999,999,999,999.99", "999999999.999999"};
  for (std::size_t i = 0; i < 2U; ++i) {
    std::string out;
    EXPECT_EQ(apply_format(cases[i].first, cases[i].second, out), FormatStatus::kOk);
    EXPECT_EQ(out, expected[i]);
  }
}

}  // namespace
}  // namespace text_format
}  // namespace formulon
