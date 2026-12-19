//
// Unit tests for the scalar `Value`. The non-scalar variants
// (Text/Array/Ref/Lambda) are intentionally out of scope here.

#include "value.h"

#include <cmath>
#include <cstdint>
#include <limits>
#include <string>
#include <string_view>

#include "gtest/gtest.h"

namespace formulon {
namespace {

constexpr ErrorCode kAllErrorCodes[] = {
    ErrorCode::Null,   ErrorCode::Div0,    ErrorCode::Value,       ErrorCode::Ref,      ErrorCode::Name,
    ErrorCode::Num,    ErrorCode::NA,      ErrorCode::GettingData, ErrorCode::Spill,    ErrorCode::Calc,
    ErrorCode::Field,  ErrorCode::Blocked, ErrorCode::Connect,     ErrorCode::External, ErrorCode::Busy,
    ErrorCode::Python, ErrorCode::Unknown,
};

TEST(ValueTest, DefaultIsBlank) {
  Value v = Value::blank();
  EXPECT_EQ(ValueKind::Blank, v.kind());
  EXPECT_TRUE(v.is_blank());
  EXPECT_FALSE(v.is_number());
  EXPECT_FALSE(v.is_boolean());
  EXPECT_FALSE(v.is_error());
  EXPECT_FALSE(v.is_text());
  EXPECT_FALSE(v.is_array());
  EXPECT_FALSE(v.is_ref());
  EXPECT_FALSE(v.is_lambda());
}

TEST(ValueTest, BlankGridProjectionPreservesKindAndEquality) {
  const Value preserved = Value::blank();
  const Value reference_grid = Value::blank(BlankGridProjection::kReferenceGridZero);
  const Value value_array = Value::blank(BlankGridProjection::kValueArrayZero);

  EXPECT_EQ(ValueKind::Blank, preserved.kind());
  EXPECT_EQ(ValueKind::Blank, reference_grid.kind());
  EXPECT_EQ(ValueKind::Blank, value_array.kind());
  EXPECT_TRUE(preserved.is_blank());
  EXPECT_TRUE(reference_grid.is_blank());
  EXPECT_TRUE(value_array.is_blank());
  EXPECT_FALSE(preserved.blank_projects_to_zero());
  EXPECT_TRUE(reference_grid.blank_projects_to_zero());
  EXPECT_TRUE(value_array.blank_projects_to_zero());
  EXPECT_FALSE(preserved.blank_counts_for_counta());
  EXPECT_FALSE(reference_grid.blank_counts_for_counta());
  EXPECT_TRUE(value_array.blank_counts_for_counta());
  EXPECT_EQ(preserved, reference_grid);
  EXPECT_EQ(reference_grid, value_array);
  EXPECT_EQ(reference_grid.promote_reference_blank_to_value_array(), value_array);
  EXPECT_EQ(value_array.promote_reference_blank_to_value_array(), value_array);
  EXPECT_EQ(preserved.promote_reference_blank_to_value_array(), preserved);

  // Empty text is a distinct scalar kind, not a projected Blank.
  const Value empty_text = Value::text("");
  EXPECT_TRUE(empty_text.is_text());
  EXPECT_FALSE(empty_text.is_blank());
  EXPECT_FALSE(empty_text.blank_projects_to_zero());
}

TEST(ValueTest, NumberFactoryRoundTrip) {
  const double samples[] = {
      0.0,
      -0.0,
      1.0,
      -1.0,
      42.0,
      1e300,
      -1e300,
      std::numeric_limits<double>::min(),
      std::numeric_limits<double>::max(),
      std::numeric_limits<double>::infinity(),
      -std::numeric_limits<double>::infinity(),
  };
  for (double d : samples) {
    Value v = Value::number(d);
    EXPECT_EQ(ValueKind::Number, v.kind());
    EXPECT_TRUE(v.is_number());
    EXPECT_EQ(d, v.as_number()) << "d=" << d;
  }

  // NaN round-trips but is not equal to itself; test separately below.
  Value nan_v = Value::number(std::numeric_limits<double>::quiet_NaN());
  EXPECT_TRUE(nan_v.is_number());
  EXPECT_TRUE(std::isnan(nan_v.as_number()));
}

TEST(ValueTest, NumberPreservesNegativeZero) {
  Value neg = Value::number(-0.0);
  Value pos = Value::number(0.0);
  EXPECT_TRUE(std::signbit(neg.as_number()));
  EXPECT_FALSE(std::signbit(pos.as_number()));
  // IEEE-754: -0.0 == 0.0.
  EXPECT_EQ(neg, pos);
}

TEST(ValueTest, NaNIsNotEqualToItself) {
  Value a = Value::number(std::numeric_limits<double>::quiet_NaN());
  Value b = Value::number(std::numeric_limits<double>::quiet_NaN());
  EXPECT_NE(a, b) << "NaN must not compare equal to itself";
  EXPECT_FALSE(a == b);
}

TEST(ValueTest, BooleanFactoryRoundTrip) {
  Value t = Value::boolean(true);
  EXPECT_EQ(ValueKind::Bool, t.kind());
  EXPECT_TRUE(t.is_boolean());
  EXPECT_TRUE(t.as_boolean());

  Value f = Value::boolean(false);
  EXPECT_EQ(ValueKind::Bool, f.kind());
  EXPECT_TRUE(f.is_boolean());
  EXPECT_FALSE(f.as_boolean());
}

TEST(ValueTest, ErrorFactoryRoundTrip) {
  for (ErrorCode c : kAllErrorCodes) {
    Value v = Value::error(c);
    EXPECT_EQ(ValueKind::Error, v.kind()) << "code=" << static_cast<int>(c);
    EXPECT_TRUE(v.is_error());
    EXPECT_EQ(c, v.as_error());
  }
}

TEST(ValueTest, ValueEqualityWithinSameKind) {
  EXPECT_EQ(Value::blank(), Value::blank());
  EXPECT_EQ(Value::number(3.14), Value::number(3.14));
  EXPECT_NE(Value::number(3.14), Value::number(2.71));
  EXPECT_EQ(Value::boolean(true), Value::boolean(true));
  EXPECT_NE(Value::boolean(true), Value::boolean(false));
  EXPECT_EQ(Value::error(ErrorCode::Div0), Value::error(ErrorCode::Div0));
  EXPECT_NE(Value::error(ErrorCode::Div0), Value::error(ErrorCode::Value));
}

TEST(ValueTest, TextFactoryRoundTrip) {
  Value v = Value::text("hello");
  EXPECT_EQ(ValueKind::Text, v.kind());
  EXPECT_TRUE(v.is_text());
  EXPECT_FALSE(v.is_blank());
  EXPECT_FALSE(v.is_number());
  EXPECT_FALSE(v.is_boolean());
  EXPECT_FALSE(v.is_error());
  EXPECT_EQ(std::string_view("hello"), v.as_text());
}

TEST(ValueTest, TextFactoryEmpty) {
  Value v = Value::text("");
  EXPECT_EQ(ValueKind::Text, v.kind());
  EXPECT_TRUE(v.is_text());
  EXPECT_EQ(std::string_view(""), v.as_text());
  EXPECT_TRUE(v.as_text().empty());
}

TEST(ValueTest, TextEqualitySameContent) {
  EXPECT_EQ(Value::text("abc"), Value::text("abc"));
  EXPECT_EQ(Value::text(""), Value::text(""));
}

TEST(ValueTest, TextEqualityDifferentContent) {
  EXPECT_NE(Value::text("abc"), Value::text("abd"));
  EXPECT_NE(Value::text("abc"), Value::text("ab"));
  EXPECT_NE(Value::text(""), Value::text("a"));
}

TEST(ValueTest, TextEqualityDifferentKind) {
  EXPECT_NE(Value::text(""), Value::blank());
  EXPECT_NE(Value::text("0"), Value::number(0.0));
  EXPECT_NE(Value::text("TRUE"), Value::boolean(true));
  EXPECT_NE(Value::text("#DIV/0!"), Value::error(ErrorCode::Div0));
}

TEST(ValueTest, TextDebugToStringQuotesAndEscapes) {
  EXPECT_EQ("Text(\"\")", Value::text("").debug_to_string());
  EXPECT_EQ("Text(\"hello\")", Value::text("hello").debug_to_string());
  // Embedded `"` is doubled to `""`.
  EXPECT_EQ("Text(\"he said \"\"hi\"\"\")", Value::text("he said \"hi\"").debug_to_string());
  // Embedded backslash is doubled to `\\`.
  EXPECT_EQ("Text(\"a\\\\b\")", Value::text("a\\b").debug_to_string());
}

TEST(ValueTest, ValueInequalityAcrossKinds) {
  EXPECT_NE(Value::blank(), Value::number(0.0));
  EXPECT_NE(Value::number(0.0), Value::boolean(false));
  EXPECT_NE(Value::number(1.0), Value::boolean(true));
  EXPECT_NE(Value::blank(), Value::boolean(false));
  EXPECT_NE(Value::number(0.0), Value::error(ErrorCode::Null));
  EXPECT_NE(Value::boolean(true), Value::error(ErrorCode::Value));
  EXPECT_NE(Value::blank(), Value::error(ErrorCode::NA));
}

TEST(ValueTest, DebugToStringFormats) {
  EXPECT_EQ("Blank", Value::blank().debug_to_string());

  // Exact number formatting is not Excel-display-exact here; we only
  // check the wrapper shape and that the payload appears.
  const std::string num = Value::number(42.0).debug_to_string();
  EXPECT_EQ(0u, num.find("Number("));
  EXPECT_EQ(num.size() - 1, num.rfind(")"));
  EXPECT_NE(std::string::npos, num.find("42"));

  EXPECT_EQ("Bool(true)", Value::boolean(true).debug_to_string());
  EXPECT_EQ("Bool(false)", Value::boolean(false).debug_to_string());
  EXPECT_EQ("Error(#DIV/0!)", Value::error(ErrorCode::Div0).debug_to_string());
  EXPECT_EQ("Error(#N/A)", Value::error(ErrorCode::NA).debug_to_string());
  EXPECT_EQ("Error(#NAME?)", Value::error(ErrorCode::Name).debug_to_string());
}

TEST(ValueTest, PictureFactoryRoundTrip) {
  const Value v = Value::picture(PicturePayload{3, 1}, 4);
  EXPECT_EQ(ValueKind::Picture, v.kind());
  EXPECT_EQ(8, static_cast<int>(ValueKind::Picture));
  EXPECT_TRUE(v.is_picture());
  EXPECT_FALSE(v.is_error());
  EXPECT_FALSE(v.is_blank());
  EXPECT_FALSE(v.is_ref());
  EXPECT_EQ(3U, v.as_picture().picture_id);
  EXPECT_EQ(1U, v.as_picture().media_id);
  EXPECT_EQ(4, v.picture_origin());
  EXPECT_FALSE(Value::number(1.0).is_picture());
}

TEST(ValueTest, PictureOriginRoundTrip) {
  const Value loaded = Value::picture(PicturePayload{0, 0}, 4);
  const Value placed = loaded.with_picture_origin(5);
  EXPECT_EQ(5, placed.picture_origin());
  EXPECT_EQ(4, loaded.picture_origin());
  EXPECT_EQ(loaded.as_picture().picture_id, placed.as_picture().picture_id);
  EXPECT_EQ(loaded.as_picture().media_id, placed.as_picture().media_id);
  EXPECT_EQ(255, loaded.with_picture_origin(255).picture_origin());
  // Any other kind is returned unchanged.
  EXPECT_EQ(Value::number(2.0), Value::number(2.0).with_picture_origin(5));
}

TEST(ValueTest, PictureEqualityIsStructural) {
  const Value v = Value::picture(PicturePayload{2, 1}, 5);
  EXPECT_EQ(v, Value::picture(PicturePayload{2, 1}, 5));
  EXPECT_NE(v, Value::picture(PicturePayload{2, 1}, 4));
  EXPECT_NE(v, Value::picture(PicturePayload{3, 1}, 5));
  EXPECT_NE(v, Value::picture(PicturePayload{2, 0}, 5));
  EXPECT_NE(v, Value::error(ErrorCode::Value));
}

TEST(ValueTest, PictureDebugString) {
  EXPECT_EQ("picture(7,2,4)", Value::picture(PicturePayload{7, 2}, 4).debug_to_string());
}

TEST(ValueTest, PictureReadsAsValueErrorAtTheReadBoundary) {
  EXPECT_EQ(Value::error(ErrorCode::Value), picture_read_as_value_error(Value::picture(PicturePayload{0, 0}, 5)));
  EXPECT_EQ(Value::number(3.0), picture_read_as_value_error(Value::number(3.0)));
  EXPECT_EQ(Value::error(ErrorCode::NA), picture_read_as_value_error(Value::error(ErrorCode::NA)));
}

TEST(ValueTest, PictureKeepsValueSizeAndTriviallyCopyable) {
  EXPECT_EQ(static_cast<std::size_t>(24), sizeof(Value));
  EXPECT_TRUE(std::is_trivially_copyable<Value>::value);
  const Value v = Value::picture(PicturePayload{0xFFFFFFFFU, 0xFFFFFFFEU}, 1);
  const Value copy = v;
  EXPECT_EQ(v, copy);
  EXPECT_EQ(0xFFFFFFFFU, copy.as_picture().picture_id);
}

TEST(ValueTest, OoxmlCodeMatchesSpec) {
  // Authoritative ECMA-376 / [MS-XLSB] error-code wire mapping.
  struct Expected {
    ErrorCode code;
    std::int32_t wire;
  };
  const Expected table[] = {
      {ErrorCode::Null, 0},     {ErrorCode::Div0, 7},     {ErrorCode::Value, 15},    {ErrorCode::Ref, 23},
      {ErrorCode::Name, 29},    {ErrorCode::Num, 36},     {ErrorCode::NA, 42},       {ErrorCode::GettingData, 43},
      {ErrorCode::Spill, 14},   {ErrorCode::Calc, 13},    {ErrorCode::Unknown, 9},   {ErrorCode::Field, 10},
      {ErrorCode::Connect, 11}, {ErrorCode::Blocked, 12}, {ErrorCode::External, 19}, {ErrorCode::Busy, 16},
      {ErrorCode::Python, 17},
  };
  for (const auto& row : table) {
    EXPECT_EQ(row.wire, ooxml_code(row.code)) << "code=" << static_cast<int>(row.code);
  }
}

TEST(ValueTest, OoxmlCodeIsConstexpr) {
  static_assert(ooxml_code(ErrorCode::Null) == 0, "Null wire code");
  static_assert(ooxml_code(ErrorCode::Div0) == 7, "Div0 wire code");
  static_assert(ooxml_code(ErrorCode::Value) == 15, "Value wire code");
  static_assert(ooxml_code(ErrorCode::NA) == 42, "NA wire code");
  static_assert(ooxml_code(ErrorCode::GettingData) == 43, "GettingData wire code");
  static_assert(ooxml_code(ErrorCode::Python) == 17, "Python wire code");
  SUCCEED();
}

TEST(ValueTest, DisplayNameMatchesSpec) {
  struct Expected {
    ErrorCode code;
    const char* text;
  };
  const Expected table[] = {
      {ErrorCode::Null, "#NULL!"},       {ErrorCode::Div0, "#DIV/0!"},
      {ErrorCode::Value, "#VALUE!"},     {ErrorCode::Ref, "#REF!"},
      {ErrorCode::Name, "#NAME?"},       {ErrorCode::Num, "#NUM!"},
      {ErrorCode::NA, "#N/A"},           {ErrorCode::GettingData, "#GETTING_DATA"},
      {ErrorCode::Spill, "#SPILL!"},     {ErrorCode::Calc, "#CALC!"},
      {ErrorCode::Field, "#FIELD!"},     {ErrorCode::Blocked, "#BLOCKED!"},
      {ErrorCode::Connect, "#CONNECT!"}, {ErrorCode::External, "#EXTERNAL!"},
      {ErrorCode::Busy, "#BUSY!"},       {ErrorCode::Python, "#PYTHON!"},
      {ErrorCode::Unknown, "#UNKNOWN!"},
  };
  for (const auto& row : table) {
    EXPECT_STREQ(row.text, display_name(row.code)) << "code=" << static_cast<int>(row.code);
  }
}

TEST(ValueTest, SizeofValueIsReasonable) {
  // The payload union is driven by the 16-byte `string_view` text member
  // (and will later be driven by a 16-byte `Reference` payload). With a
  // 1-byte tag and alignment padding the struct lands at 24 bytes on
  // every platform Formulon targets. Enforcing this in a test (in
  // addition to the static_assert in value.h) gives a louder failure.
  EXPECT_LE(sizeof(Value), static_cast<std::size_t>(24));
  EXPECT_TRUE(std::is_trivially_copyable<Value>::value);
}

static_assert(sizeof(Value) <= 24, "Value ABI budget");
static_assert(std::is_trivially_copyable_v<Value>, "Value must remain trivially copyable");

TEST(ValueTest, AllErrorCodesHaveWireCodeAndDisplayName) {
  // Sanity: every `ErrorCode` listed in kAllErrorCodes has both a
  // non-negative wire code and a non-empty display string.
  for (ErrorCode c : kAllErrorCodes) {
    EXPECT_GE(ooxml_code(c), 0) << "code=" << static_cast<int>(c);
    const char* name = display_name(c);
    ASSERT_NE(nullptr, name);
    EXPECT_GT(std::string(name).size(), 0u) << "code=" << static_cast<int>(c);
    EXPECT_EQ('#', name[0]) << "code=" << static_cast<int>(c);
  }
}

TEST(ValueTest, ErrorTableMatchesIndividualAccessors) {
  // The consolidated `kErrorTable` is the single source of truth for both
  // `display_name` and `ooxml_code`. Pinning the table entries against the
  // previously hand-written switch values guards against accidental edits
  // to the table re-ordering codes or drifting from the OOXML wire spec.
  struct Expected {
    ErrorCode code;
    const char* name;
    std::int32_t wire;
  };
  const Expected expected[] = {
      {ErrorCode::Null, "#NULL!", 0},        {ErrorCode::Div0, "#DIV/0!", 7},
      {ErrorCode::Value, "#VALUE!", 15},     {ErrorCode::Ref, "#REF!", 23},
      {ErrorCode::Name, "#NAME?", 29},       {ErrorCode::Num, "#NUM!", 36},
      {ErrorCode::NA, "#N/A", 42},           {ErrorCode::GettingData, "#GETTING_DATA", 43},
      {ErrorCode::Spill, "#SPILL!", 14},     {ErrorCode::Calc, "#CALC!", 13},
      {ErrorCode::Field, "#FIELD!", 10},     {ErrorCode::Blocked, "#BLOCKED!", 12},
      {ErrorCode::Connect, "#CONNECT!", 11}, {ErrorCode::External, "#EXTERNAL!", 19},
      {ErrorCode::Busy, "#BUSY!", 16},       {ErrorCode::Python, "#PYTHON!", 17},
      {ErrorCode::Unknown, "#UNKNOWN!", 9},
  };
  // Cover every declared code exactly once; the table size invariant is
  // also enforced via `static_assert` in `value.h`.
  ASSERT_EQ(sizeof(kAllErrorCodes) / sizeof(kAllErrorCodes[0]), sizeof(expected) / sizeof(expected[0]));
  for (const auto& row : expected) {
    const ErrorCodeInfo& info = error_info(row.code);
    EXPECT_STREQ(row.name, info.display_name) << "code=" << static_cast<int>(row.code);
    EXPECT_EQ(row.wire, info.ooxml_code) << "code=" << static_cast<int>(row.code);
    // Wrapper accessors must agree with the table entry they delegate to.
    EXPECT_STREQ(row.name, display_name(row.code)) << "code=" << static_cast<int>(row.code);
    EXPECT_EQ(row.wire, ooxml_code(row.code)) << "code=" << static_cast<int>(row.code);
  }
}

TEST(ValueTest, ErrorTableIsConstexprIndexable) {
  // The table is `constexpr` and indexed by enum ordinal; this test pins
  // a few spot checks at compile time so a regression that loses the
  // constexpr-ness (e.g. accidental runtime branching) fails the build.
  static_assert(error_info(ErrorCode::Null).ooxml_code == 0, "Null wire code");
  static_assert(error_info(ErrorCode::Div0).ooxml_code == 7, "Div0 wire code");
  static_assert(error_info(ErrorCode::Unknown).ooxml_code == 9, "Unknown wire code");
  static_assert(display_name(ErrorCode::Div0)[1] == 'D', "Div0 display starts with #D");
  SUCCEED();
}

#if GTEST_HAS_DEATH_TEST
// A GROUPBY group's #VALUE! carries its array: a copy keeps it, every reader
// comparing the error sees a plain #VALUE!, and stripping leaves the plain error.
TEST(ValueTest, GroupValueErrorCarriesItsArrayBehindAPlainValueError) {
  const Value cells[] = {Value::number(1), Value::number(2)};
  const ArrayValue group{2U, 1U, cells};
  const Value computed = Value::group_value_error(&group, /*computed=*/true);
  const Value copy = computed;
  ASSERT_TRUE(copy.is_error());
  EXPECT_EQ(copy.as_error(), ErrorCode::Value);
  EXPECT_EQ(copy.error_group_value(), &group);
  EXPECT_TRUE(copy.error_group_value_computed());
  EXPECT_EQ(copy, Value::error(ErrorCode::Value));

  const Value whole = Value::group_value_error(&group, /*computed=*/false);
  EXPECT_EQ(whole.error_group_value(), &group);
  EXPECT_FALSE(whole.error_group_value_computed());

  const Value plain = computed.without_group_value();
  EXPECT_EQ(plain.error_group_value(), nullptr);
  EXPECT_FALSE(plain.error_group_value_computed());
  EXPECT_EQ(plain.as_error(), ErrorCode::Value);
  EXPECT_EQ(computed.without_error_handle().error_group_value(), nullptr);

  EXPECT_EQ(Value::error(ErrorCode::Value).error_group_value(), nullptr);
  EXPECT_EQ(Value::number(1).without_group_value(), Value::number(1));
}

// INDEX's selected mark rides on the Array arm only: equality ignores it,
// clearing it leaves the same array, and no other kind takes it.
TEST(ValueTest, ArraySelectedMarkIsInvisibleToEquality) {
  const Value cells[] = {Value::number(1), Value::number(2)};
  const ArrayValue arr{2U, 1U, cells};
  const Value plain = Value::array(&arr);
  const Value selected = plain.with_array_selected();
  EXPECT_FALSE(plain.array_selected());
  EXPECT_TRUE(selected.array_selected());
  EXPECT_EQ(selected, plain);
  EXPECT_EQ(selected.as_array(), &arr);
  EXPECT_FALSE(selected.without_array_selected().array_selected());
  EXPECT_FALSE(Value::number(1).with_array_selected().array_selected());
  EXPECT_FALSE(Value::group_value_error(&arr, /*computed=*/true).array_selected());
}

TEST(ValueDeathTest, AsNumberOnBlankAborts) {
  Value v = Value::blank();
  EXPECT_DEATH(v.as_number(), ".*");
}

TEST(ValueDeathTest, AsBooleanOnNumberAborts) {
  Value v = Value::number(1.0);
  EXPECT_DEATH(v.as_boolean(), ".*");
}

TEST(ValueDeathTest, AsErrorOnBooleanAborts) {
  Value v = Value::boolean(true);
  EXPECT_DEATH(v.as_error(), ".*");
}

TEST(ValueDeathTest, AsNumberOnErrorAborts) {
  Value v = Value::error(ErrorCode::Div0);
  EXPECT_DEATH(v.as_number(), ".*");
}

TEST(ValueDeathTest, AsTextOnNumberAborts) {
  Value v = Value::number(1.0);
  EXPECT_DEATH(v.as_text(), ".*");
}

TEST(ValueDeathTest, AsNumberOnTextAborts) {
  Value v = Value::text("abc");
  EXPECT_DEATH(v.as_number(), ".*");
}

TEST(ValueDeathTest, AsPictureOnErrorAborts) {
  Value v = Value::error(ErrorCode::Value);
  EXPECT_DEATH(v.as_picture(), ".*");
  EXPECT_DEATH(v.picture_origin(), ".*");
}
#endif  // GTEST_HAS_DEATH_TEST

}  // namespace
}  // namespace formulon
