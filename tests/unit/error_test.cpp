//
// Unit tests for Error / FormulonErrorCode utilities.

#include "utils/error.h"

#include <cstdint>
#include <string>

#include "gtest/gtest.h"

namespace formulon {
namespace {

TEST(ErrorTest, MakeErrorStoresFields) {
  Error err = make_error(FormulonErrorCode::kInvalidArgument, "bad argument");
  EXPECT_EQ(FormulonErrorCode::kInvalidArgument, err.code);
  EXPECT_EQ("bad argument", err.message());
  EXPECT_TRUE(err.context().empty());
}

TEST(ErrorTest, MakeErrorWithContextPreservesContext) {
  Error err = make_error(FormulonErrorCode::kIoFileNotFound, "open failed", "path=workbook.xlsx");
  EXPECT_EQ(FormulonErrorCode::kIoFileNotFound, err.code);
  EXPECT_EQ("open failed", err.message());
  EXPECT_EQ("path=workbook.xlsx", err.context());
}

TEST(ErrorTest, DefaultErrorHasEmptyTexts) {
  const Error err;
  EXPECT_EQ(FormulonErrorCode::kInternalError, err.code);
  EXPECT_TRUE(err.message().empty());
  EXPECT_TRUE(err.context().empty());
}

TEST(ErrorTest, CopyOwnsItsTexts) {
  const Error original = make_error(FormulonErrorCode::kNotFound, "missing", "name=a");
  Error copy = original;
  copy.append_context(" ref=B2");
  EXPECT_EQ(FormulonErrorCode::kNotFound, copy.code);
  EXPECT_EQ("missing", copy.message());
  EXPECT_EQ("name=a ref=B2", copy.context());
  EXPECT_EQ("name=a", original.context());
  copy = Error();
  EXPECT_TRUE(copy.message().empty());
  copy = original;
  EXPECT_EQ("name=a", copy.context());
}

TEST(ErrorTest, TextsOfADefaultErrorCanBeSet) {
  Error err;
  err.set_message("late");
  EXPECT_EQ("late", err.message());
  EXPECT_TRUE(err.context().empty());
}

TEST(ErrorTest, StaysTwoWordsSoPropagationIsCheap) {
  EXPECT_LE(sizeof(Error), 2U * sizeof(void*));
}

TEST(ErrorTest, ErrorCodeNameRoundTrip) {
  struct Sample {
    FormulonErrorCode code;
    const char* name;
  };
  const Sample samples[] = {
      {FormulonErrorCode::kOk, "kOk"},
      {FormulonErrorCode::kAlreadyExists, "kAlreadyExists"},
      {FormulonErrorCode::kSheetIndexOutOfRange, "kSheetIndexOutOfRange"},
      {FormulonErrorCode::kIndexOutOfRange, "kIndexOutOfRange"},
      {FormulonErrorCode::kParserUnexpectedToken, "kParserUnexpectedToken"},
      {FormulonErrorCode::kEvalPivotInvalid, "kEvalPivotInvalid"},
      {FormulonErrorCode::kFunctionOverflow, "kFunctionOverflow"},
      {FormulonErrorCode::kGraphRecalcReentrant, "kGraphRecalcReentrant"},
      {FormulonErrorCode::kIoZipSlip, "kIoZipSlip"},
      {FormulonErrorCode::kSecurityResourceLimit, "kSecurityResourceLimit"},
      {FormulonErrorCode::kBindingInvalidHandle, "kBindingInvalidHandle"},
      {FormulonErrorCode::kAutoFilterInvalid, "kAutoFilterInvalid"},
  };
  for (const auto& s : samples) {
    EXPECT_STREQ(s.name, to_cstring(s.code)) << "code=" << static_cast<int>(s.code);
  }
}

TEST(ErrorTest, ErrorCodesAreWithinDocumentedRanges) {
  // Each code lies in its module's 1000-wide band.
  constexpr auto band = [](FormulonErrorCode code) { return static_cast<int32_t>(code) / 1000; };
  static_assert(static_cast<int32_t>(FormulonErrorCode::kOk) == 0, "kOk must be zero");
  static_assert(band(FormulonErrorCode::kPreconditionFailed) == 0, "general band is 0-999");
  static_assert(band(FormulonErrorCode::kSheetIndexOutOfRange) == 0, "general band is 0-999");
  static_assert(band(FormulonErrorCode::kInvalidSheetName) == 0, "general band is 0-999");
  static_assert(band(FormulonErrorCode::kIndexOutOfRange) == 0, "general band is 0-999");
  static_assert(band(FormulonErrorCode::kParserUnexpectedToken) == 1, "parser band is 1000-1999");
  static_assert(band(FormulonErrorCode::kEvalPivotMissing) == 2, "evaluator band is 2000-2999");
  static_assert(band(FormulonErrorCode::kFunctionOverflow) == 3, "functions band is 3000-3999");
  static_assert(band(FormulonErrorCode::kGraphScheduleFailed) == 4, "graph band is 4000-4999");
  static_assert(band(FormulonErrorCode::kIoFileNotFound) == 5, "I/O band is 5000-5999");
  static_assert(band(FormulonErrorCode::kSecurityResourceLimit) == 6, "security band is 6000-6999");
  static_assert(band(FormulonErrorCode::kBindingInvalidHandle) == 7, "bindings band is 7000-7999");
  static_assert(band(FormulonErrorCode::kDataTableInvalid) == 8, "pivot band is 8000-8999");
  SUCCEED();
}

TEST(ErrorTest, WorkbookStructuralCodesUseGeneralNumbers) {
  EXPECT_EQ(10, static_cast<int32_t>(FormulonErrorCode::kSheetIndexOutOfRange));
  EXPECT_EQ(11, static_cast<int32_t>(FormulonErrorCode::kInvalidSheetName));
  EXPECT_EQ(13, static_cast<int32_t>(FormulonErrorCode::kIndexOutOfRange));
  EXPECT_EQ(3004, static_cast<int32_t>(FormulonErrorCode::kFunctionOverflow));
  EXPECT_EQ(6005, static_cast<int32_t>(FormulonErrorCode::kSecurityResourceLimit));
}

TEST(ErrorTest, UnknownEnumValueFallsBackToUnknown) {
  const auto bogus = static_cast<FormulonErrorCode>(123456);
  EXPECT_STREQ("kUnknownError", to_cstring(bogus));
}

}  // namespace
}  // namespace formulon
