//
// End-to-end tests for a miscellaneous batch of builtins that do not fit
// neatly into the per-category test files: XOR (logical), DAYS360,
// NETWORKDAYS.INTL, WORKDAY.INTL, NOW, TODAY (date/time), and AREAS
// (reference). Each test parses a formula, evaluates it through the
// default registry, and asserts the resulting Value. The structured cases
// for NETWORKDAYS.INTL / WORKDAY.INTL reuse `EvalSourceIn` against a
// bound workbook so the range-sourced holiday path is exercised alongside
// the inline-array form.

#include <chrono>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <ctime>
#include <initializer_list>
#include <string>
#include <string_view>
#include <utility>

#include "cell.h"
#include "eval/cell_evaluator.h"
#include "eval/eval_context.h"
#include "eval/eval_state.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "eval/tree_walker.h"
#include "gtest/gtest.h"
#include "parser/ast.h"
#include "parser/parser.h"
#include "sheet.h"
#include "util/test_eval_helpers.h"
#include "utils/arena.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

using formulon::test::EvalSource;
using formulon::test::EvalSourceIn;

// Computes the Excel serial date+time for the current local wall clock.
// Used by the NOW / TODAY tests to derive an expected value from the same
// clock the impl reads. Returns a pair (date_serial, tod_fraction) so the
// test can assert the two halves independently.
struct LocalNowExpect {
  double date_serial;
  double tod_fraction;
};

LocalNowExpect ExpectedLocalNow() {
  using std::chrono::system_clock;
  const std::time_t tt = system_clock::to_time_t(system_clock::now());
  std::tm local{};
#if defined(_WIN32)
  localtime_s(&local, &tt);
#else
  localtime_r(&tt, &local);
#endif
  const int y = local.tm_year + 1900;
  const int m = local.tm_mon + 1;
  const int d = local.tm_mday;
  // Compute the Excel serial by delegating to the engine's own DATE impl
  // via a formula so any future epoch adjustment stays in one place.
  std::string src = "=DATE(" + std::to_string(y) + "," + std::to_string(m) + "," + std::to_string(d) + ")";
  const Value v = EvalSource(src);
  EXPECT_TRUE(v.is_number());
  const double date_serial = v.is_number() ? v.as_number() : 0.0;
  const double tod = (static_cast<double>(local.tm_hour) * 3600.0 + static_cast<double>(local.tm_min) * 60.0 +
                      static_cast<double>(local.tm_sec)) /
                     86400.0;
  return LocalNowExpect{date_serial, tod};
}

// ---------------------------------------------------------------------------
// Registry pin -- catches accidental drops / renames during refactors.
// ---------------------------------------------------------------------------

TEST(BuiltinsMiscRegistry, AllNamesRegistered) {
  // XOR lives in the eager FunctionRegistry. The date1904-sensitive calendar
  // functions (NOW / TODAY / DAYS360) moved to the lazy dispatch table so the
  // workbook date epoch (`EvalContext::date1904()`) can reach them, and AREAS
  // / NETWORKDAYS.INTL / WORKDAY.INTL are lazy too. Lazy forms resolve via
  // evaluation rather than a direct registry lookup.
  const FunctionRegistry& reg = default_registry();
  EXPECT_NE(reg.lookup("XOR"), nullptr);
  // NOW / TODAY return a positive serial; DAYS360 a day count; AREAS(A1) is 1.
  EXPECT_TRUE(EvalSource("=TODAY()").is_number());
  EXPECT_TRUE(EvalSource("=NOW()").is_number());
  EXPECT_TRUE(EvalSource("=DAYS360(DATE(2020,1,1),DATE(2020,2,1))").is_number());
  const Value areas = EvalSource("=AREAS(A1)");
  ASSERT_TRUE(areas.is_number());
  EXPECT_EQ(areas.as_number(), 1.0);
}

// AREAS recurses into the branch that CHOOSE / IF selects, so a branch that
// is itself a union reports its real area count rather than collapsing to 1.
TEST(BuiltinsAreas, ChooseSelectsUnionBranch) {
  const Value v = EvalSource("=AREAS(CHOOSE(2,A1:B2,(C1,D1)))");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsAreas, ChooseSelectsSingleReferenceBranch) {
  const Value v = EvalSource("=AREAS(CHOOSE(1,A1:B2,(C1,D1)))");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1.0);
}

TEST(BuiltinsAreas, HugeChooseSelectorIsValueWithoutNarrowing) {
  const Value v = EvalSource("=AREAS(CHOOSE(1E100,A1,B1))");
  ASSERT_TRUE(v.is_error()) << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsAreas, IfTrueSelectsUnionBranch) {
  const Value v = EvalSource("=AREAS(IF(TRUE,(A1,B2),C3:D4))");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsAreas, IfFalseSelectsElseUnionBranch) {
  const Value v = EvalSource("=AREAS(IF(FALSE,A1:B2,(C1,D1,E1)))");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 3.0);
}

// AREAS evaluates INDIRECT instead of counting the call as one opaque
// reference. INDIRECT builds at most one rectangle, so a union string names
// nothing it can return and the #REF! travels out through AREAS.
TEST(BuiltinsAreas, IndirectOfAUnionStringIsARefError) {
  const Value v = EvalSource("=AREAS(INDIRECT(\"A1,B2\"))");
  ASSERT_TRUE(v.is_error()) << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

TEST(BuiltinsAreas, IndirectOfASingleReferenceOrRangeIsOneArea) {
  // Needs a bound sheet: INDIRECT has to actually resolve for the count to
  // be reached at all.
  Workbook wb = Workbook::create();
  const Value single = EvalSourceIn("=AREAS(INDIRECT(\"A1\"))", wb, wb.sheet(0));
  ASSERT_TRUE(single.is_number()) << single.debug_to_string();
  EXPECT_EQ(single.as_number(), 1.0);
  const Value range = EvalSourceIn("=AREAS(INDIRECT(\"A1:B2\"))", wb, wb.sheet(0));
  ASSERT_TRUE(range.is_number()) << range.debug_to_string();
  EXPECT_EQ(range.as_number(), 1.0);
}

TEST(BuiltinsAreas, IndirectOfASheetQualifiedUnionIsAlsoARefError) {
  const Value v = EvalSource("=AREAS(INDIRECT(\"Sheet1!A1,B2,C3:D4\"))");
  ASSERT_TRUE(v.is_error()) << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

TEST(BuiltinsAreas, IndirectOfAnUnresolvableNameIsARefError) {
  // A name the workbook does not define resolves to nothing, so AREAS has
  // no reference to count and reports INDIRECT's own error.
  const Value v = EvalSource("=AREAS(INDIRECT(\"SomeName\"))");
  ASSERT_TRUE(v.is_error()) << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

// ---------------------------------------------------------------------------
// XOR
// ---------------------------------------------------------------------------

TEST(BuiltinsXor, TrueFalseIsTrue) {
  const Value v = EvalSource("=XOR(TRUE,FALSE)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(BuiltinsXor, TwoTrueIsFalse) {
  const Value v = EvalSource("=XOR(TRUE,TRUE)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

TEST(BuiltinsXor, TwoFalseIsFalse) {
  const Value v = EvalSource("=XOR(FALSE,FALSE)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

TEST(BuiltinsXor, ThreeTrueIsTrue) {
  // Odd number of TRUE -> TRUE.
  const Value v = EvalSource("=XOR(TRUE,TRUE,TRUE)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(BuiltinsXor, FourTrueIsFalse) {
  const Value v = EvalSource("=XOR(TRUE,TRUE,TRUE,TRUE)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

TEST(BuiltinsXor, NumericCoerce) {
  // 1 -> TRUE, 0 -> FALSE; XOR(1,0) -> TRUE.
  const Value v = EvalSource("=XOR(1,0)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(BuiltinsXor, SingleArgumentPassesThrough) {
  // XOR(TRUE) -> TRUE, XOR(FALSE) -> FALSE. The `min_arity = 1` guard
  // means zero-argument calls are rejected at dispatch time.
  const Value a = EvalSource("=XOR(TRUE)");
  ASSERT_TRUE(a.is_boolean());
  EXPECT_TRUE(a.as_boolean());
  const Value b = EvalSource("=XOR(FALSE)");
  ASSERT_TRUE(b.is_boolean());
  EXPECT_FALSE(b.as_boolean());
}

TEST(BuiltinsXor, InlineArrayOddCountTrue) {
  // {TRUE,FALSE,TRUE} has two TRUE values -> FALSE.
  const Value v = EvalSource("=XOR({TRUE,FALSE,TRUE})");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

TEST(BuiltinsXor, NonNumericTextYieldsValue) {
  const Value v = EvalSource("=XOR(\"abc\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsXor, ErrorPropagates) {
  const Value v = EvalSource("=XOR(#REF!,TRUE)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

TEST(BuiltinsXor, ZeroArgsIsArityViolation) {
  const Value v = EvalSource("=XOR()");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

// ---------------------------------------------------------------------------
// DAYS360
// ---------------------------------------------------------------------------

TEST(BuiltinsDays360, FullYearIs360) {
  const Value v = EvalSource("=DAYS360(DATE(2024,1,1),DATE(2025,1,1))");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 360.0);
}

TEST(BuiltinsDays360, Jan31ToFeb28UsMethod) {
  // US/NASD: start day 31 becomes 30; end day 28 stays. Result:
  // 360*0 + 30*(2-1) + (28-30) = 28. (No step 1 trigger because end < 31.)
  const Value v = EvalSource("=DAYS360(DATE(2024,1,31),DATE(2024,2,28))");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 28.0);
}

TEST(BuiltinsDays360, Jan31ToFeb28EuropeanMethod) {
  // European: both days capped at 30, so start 31->30, end 28 unchanged.
  // 360*0 + 30*1 + (28-30) = 28. Same as US here because start's 31 is
  // the only difference, and both methods reduce it.
  const Value v = EvalSource("=DAYS360(DATE(2024,1,31),DATE(2024,2,28),TRUE)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 28.0);
}

TEST(BuiltinsDays360, Jan31ToMar31EuropeanMethod) {
  // European: both 31s become 30, so 2 months * 30 = 60.
  const Value v = EvalSource("=DAYS360(DATE(2024,1,31),DATE(2024,3,31),TRUE)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 60.0);
}

TEST(BuiltinsDays360, Jan31ToMar31UsMethod) {
  // US: start 31 + end 31 -> start_is_last=true, step 2 fires (end day
  // becomes 30), then start becomes 30. Result: 360*0 + 30*(3-1) +
  // (30-30) = 60.
  const Value v = EvalSource("=DAYS360(DATE(2024,1,31),DATE(2024,3,31))");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 60.0);
}

TEST(BuiltinsDays360, End31StartUnder30UsRolls) {
  // US: start day < 30, end day = 31 -> end becomes 1, end month +=1.
  // DATE(2024,2,15) -> DATE(2024,3,31): start=(2024,2,15), end after
  // rule 1 = (2024,4,1). Result: 360*0 + 30*(4-2) + (1-15) = 46.
  const Value v = EvalSource("=DAYS360(DATE(2024,2,15),DATE(2024,3,31))");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 46.0);
}

TEST(BuiltinsDays360, End31StartUnder30EuropeanNoRoll) {
  // European: end 31 becomes 30, no month-roll. Result:
  // 360*0 + 30*(3-2) + (30-15) = 45.
  const Value v = EvalSource("=DAYS360(DATE(2024,2,15),DATE(2024,3,31),TRUE)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 45.0);
}

TEST(BuiltinsDays360, ReversedInputsReturnNegative) {
  // DAYS360 accepts any order; (end < start) produces a negative count.
  const Value v = EvalSource("=DAYS360(DATE(2025,1,1),DATE(2024,1,1))");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), -360.0);
}

TEST(BuiltinsDays360, NegativeSerialIsNum) {
  // Negative coerced serial -> #NUM! (ymd_from_serial rejects pre-epoch).
  const Value v = EvalSource("=DAYS360(-1,DATE(2024,1,1))");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(BuiltinsDays360, OutOfRangeSerialIsNum) {
  const Value v = EvalSource("=DAYS360(1E300,DATE(2024,1,1))");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(BuiltinsDays360, Feb28NonLeapStartUsMethod) {
  // US/NASD: a non-leap Feb 28 start is the last day of its month, so it
  // becomes day 30 -- same as a day-31 start -- per date_time::yearfrac_us30_360.
  // 360*0 + 30*(3-2) + (15-30) = 15.
  const Value v = EvalSource("=DAYS360(DATE(2023,2,28),DATE(2023,3,15))");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 15.0);
}

TEST(BuiltinsDays360, Feb29LeapStartUsMethod) {
  // US/NASD: a leap-year Feb 29 start is also the last day of its month.
  // 360*0 + 30*(3-2) + (15-30) = 15.
  const Value v = EvalSource("=DAYS360(DATE(2024,2,29),DATE(2024,3,15))");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 15.0);
}

TEST(BuiltinsDays360, Feb28NonLeapStartEndDay31UsMethod) {
  // Once Feb 28 becomes day 30 (>= 30), the "end day 31" rule collapses
  // the end day to 30 rather than rolling to the next month.
  // 360*0 + 30*(3-2) + (30-30) = 30.
  const Value v = EvalSource("=DAYS360(DATE(2023,2,28),DATE(2023,3,31))");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 30.0);
}

TEST(BuiltinsDays360, ErrorPropagates) {
  const Value v = EvalSource("=DAYS360(\"abc\",DATE(2024,1,1))");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

// ---------------------------------------------------------------------------
// NETWORKDAYS.INTL
// ---------------------------------------------------------------------------

TEST(BuiltinsNetworkdaysIntl, DefaultMatchesNetworkdays) {
  // Default weekend = 1 (Sat+Sun). Should match NETWORKDAYS exactly.
  const Value a = EvalSource("=NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,12))");
  const Value b = EvalSource("=NETWORKDAYS(DATE(2024,1,1),DATE(2024,1,12))");
  ASSERT_TRUE(a.is_number());
  ASSERT_TRUE(b.is_number());
  EXPECT_EQ(a.as_number(), b.as_number());
  EXPECT_EQ(a.as_number(), 10.0);
}

TEST(BuiltinsNetworkdaysIntl, ExplicitWeekend1) {
  const Value v = EvalSource("=NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,14),1)");
  // Mon Jan 1 .. Sun Jan 14 with Sat+Sun as weekend -> 10 weekdays.
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 10.0);
}

TEST(BuiltinsNetworkdaysIntl, StringMaskMatchesWeekend1) {
  // "0000011" = Sat+Sun weekend (positions 5,6). Should match default.
  const Value v = EvalSource("=NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,14),\"0000011\")");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 10.0);
}

TEST(BuiltinsNetworkdaysIntl, SundayOnlyWeekend) {
  // Selector 11 = Sunday only. Mon Jan 1 .. Sun Jan 7 = 7 days, minus 1
  // Sunday -> 6 working days.
  const Value v = EvalSource("=NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,7),11)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 6.0);
}

TEST(BuiltinsNetworkdaysIntl, AllWeekendMaskCountsZero) {
  const Value v = EvalSource("=NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,14),\"1111111\")");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(BuiltinsNetworkdaysIntl, InvalidSelectorIsNum) {
  // 8 is not a valid paired-weekend code; 11..17 reserved for singles.
  const Value v = EvalSource("=NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,14),8)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(BuiltinsNetworkdaysIntl, HugeSelectorIsNumWithoutNarrowing) {
  // The selector is checked in double form before the weekend-table index is
  // narrowed. A finite value outside both Excel selector windows remains
  // #NUM! and must not invoke a floating-to-int overflow conversion.
  const Value v = EvalSource("=NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,14),1E100)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(BuiltinsNetworkdaysIntl, InlineArrayHolidays) {
  // Jan 1 + Jan 2 as holidays, default Sat+Sun weekend. Jan 1..Jan 5
  // has 5 weekdays; minus 2 -> 3.
  const Value v = EvalSource("=NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,5),1,{45292,45293})");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 3.0);
}

TEST(BuiltinsNetworkdaysIntl, RangeHolidays) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(45292.0));  // 2024-01-01
  wb.sheet(0).set_cell_value(1, 0, Value::number(45293.0));  // 2024-01-02
  const Value v = EvalSourceIn("=NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,5),1,A1:A2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 3.0);
}

TEST(BuiltinsNetworkdaysIntl, ReversedRangeNegates) {
  const Value v = EvalSource("=NETWORKDAYS.INTL(DATE(2024,1,12),DATE(2024,1,1))");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), -10.0);
}

TEST(BuiltinsNetworkdaysIntl, ErrorPropagates) {
  const Value v = EvalSource("=NETWORKDAYS.INTL(\"abc\",DATE(2024,1,5))");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsNetworkdaysIntl, RejectsOutOfRangeSerialBeforeIteration) {
  const Value v = EvalSource("=NETWORKDAYS.INTL(1,1000000000)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

// ---------------------------------------------------------------------------
// WORKDAY.INTL
// ---------------------------------------------------------------------------

TEST(BuiltinsWorkdayIntl, DefaultMatchesWorkday) {
  const Value a = EvalSource("=WORKDAY.INTL(DATE(2024,1,1),5)");
  const Value b = EvalSource("=WORKDAY(DATE(2024,1,1),5)");
  ASSERT_TRUE(a.is_number());
  ASSERT_TRUE(b.is_number());
  EXPECT_EQ(a.as_number(), b.as_number());
}

TEST(BuiltinsWorkdayIntl, ForwardWithExplicitWeekend1) {
  // Mon Jan 1 + 5 working days (Sat+Sun weekend) -> Mon Jan 8.
  const Value v = EvalSource("=WORKDAY.INTL(DATE(2024,1,1),5,1)");
  const Value exp = EvalSource("=DATE(2024,1,8)");
  ASSERT_TRUE(v.is_number());
  ASSERT_TRUE(exp.is_number());
  EXPECT_EQ(v.as_number(), exp.as_number());
}

TEST(BuiltinsWorkdayIntl, StringMaskSameAsSelector1) {
  const Value v = EvalSource("=WORKDAY.INTL(DATE(2024,1,1),5,\"0000011\")");
  const Value exp = EvalSource("=DATE(2024,1,8)");
  ASSERT_TRUE(v.is_number());
  ASSERT_TRUE(exp.is_number());
  EXPECT_EQ(v.as_number(), exp.as_number());
}

TEST(BuiltinsWorkdayIntl, SundayOnlyWeekend) {
  // Single-day weekend (Sun only). Mon Jan 1 + 5 working days, skipping
  // only Sunday Jan 7 -> Sat Jan 6 is a working day, so:
  //   Day 1: Tue Jan 2, Day 2: Wed Jan 3, Day 3: Thu Jan 4,
  //   Day 4: Fri Jan 5, Day 5: Sat Jan 6. Result: Sat Jan 6.
  const Value v = EvalSource("=WORKDAY.INTL(DATE(2024,1,1),5,11)");
  const Value exp = EvalSource("=DATE(2024,1,6)");
  ASSERT_TRUE(v.is_number());
  ASSERT_TRUE(exp.is_number());
  EXPECT_EQ(v.as_number(), exp.as_number());
}

TEST(BuiltinsWorkdayIntl, WithHolidays) {
  // Same setup as WORKDAY's HolidaysExtendForward test.
  const Value v = EvalSource("=WORKDAY.INTL(DATE(2024,1,1),5,1,{45293,45294})");
  const Value exp = EvalSource("=DATE(2024,1,10)");
  ASSERT_TRUE(v.is_number());
  ASSERT_TRUE(exp.is_number());
  EXPECT_EQ(v.as_number(), exp.as_number());
}

TEST(BuiltinsWorkdayIntl, ZeroDaysReturnsStart) {
  const Value v = EvalSource("=WORKDAY.INTL(DATE(2024,1,3),0,1)");
  const Value exp = EvalSource("=DATE(2024,1,3)");
  ASSERT_TRUE(v.is_number());
  ASSERT_TRUE(exp.is_number());
  EXPECT_EQ(v.as_number(), exp.as_number());
}

TEST(BuiltinsWorkdayIntl, AllWeekendStringRejected) {
  const Value v = EvalSource("=WORKDAY.INTL(DATE(2024,1,1),5,\"1111111\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsWorkdayIntl, InvalidSelectorIsNum) {
  const Value v = EvalSource("=WORKDAY.INTL(DATE(2024,1,1),5,8)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(BuiltinsWorkdayIntl, BackwardDays) {
  // Mon Jan 15 - 5 working days (Sat+Sun weekend) -> Mon Jan 8.
  const Value v = EvalSource("=WORKDAY.INTL(DATE(2024,1,15),-5,1)");
  const Value exp = EvalSource("=DATE(2024,1,8)");
  ASSERT_TRUE(v.is_number());
  ASSERT_TRUE(exp.is_number());
  EXPECT_EQ(v.as_number(), exp.as_number());
}

TEST(BuiltinsWorkdayIntl, ErrorPropagates) {
  const Value v = EvalSource("=WORKDAY.INTL(\"abc\",5)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsWorkdayIntl, RejectsOutOfRangeDayCountBeforeIteration) {
  const Value v = EvalSource("=WORKDAY.INTL(1,1000000000)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

// ---------------------------------------------------------------------------
// Weekday-rotation cross-check: 2024-01-01 must be a Monday. If this
// assertion ever fails, the Mon=0 rotation inside `is_weekend_masked`
// has drifted and every INTL variant will return wrong counts.
// ---------------------------------------------------------------------------

TEST(BuiltinsWorkdayIntl, Jan012024IsMonday) {
  // Using selector 12 = "Mon only" weekend: 2024-01-01 is a Monday, so
  // a same-day count should be 0; a 2024-01-02 interval should have 1.
  const Value a = EvalSource("=NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,1),12)");
  ASSERT_TRUE(a.is_number());
  EXPECT_EQ(a.as_number(), 0.0);
  const Value b = EvalSource("=NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,2),12)");
  ASSERT_TRUE(b.is_number());
  EXPECT_EQ(b.as_number(), 1.0);
}

// ---------------------------------------------------------------------------
// NOW / TODAY
//
// These are time-dependent; compare against a freshly-read local wall
// clock with a generous tolerance to stay robust under CI scheduling
// jitter.
// ---------------------------------------------------------------------------

TEST(BuiltinsNow, WithinFiveSecondsOfWallClock) {
  const LocalNowExpect exp = ExpectedLocalNow();
  const double expected_serial = exp.date_serial + exp.tod_fraction;
  const Value v = EvalSource("=NOW()");
  ASSERT_TRUE(v.is_number());
  // 5-second tolerance in serial-day units.
  EXPECT_NEAR(v.as_number(), expected_serial, 5.0 / 86400.0);
}

TEST(BuiltinsNow, ZeroArgsArity) {
  // NOW takes no arguments; any arg is an arity violation.
  const Value v = EvalSource("=NOW(1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsToday, IsFloorOfNow) {
  // floor(NOW()) must equal TODAY() exactly whenever no real local
  // midnight boundary was crossed while this test ran -- a systematic
  // UTC/local mixup is exactly 1.0 serial days off and must not be
  // masked by a tolerance that size. Bracket the engine reads with
  // independent wall-clock reads (ExpectedLocalNow) and only skip the
  // iteration if a boundary genuinely moved during the test's own
  // microsecond-scale runtime; otherwise assert strict equality.
  const LocalNowExpect exp_before = ExpectedLocalNow();
  const Value today_before = EvalSource("=TODAY()");
  ASSERT_TRUE(today_before.is_number());
  const Value now = EvalSource("=NOW()");
  ASSERT_TRUE(now.is_number());
  const Value today_after = EvalSource("=TODAY()");
  ASSERT_TRUE(today_after.is_number());
  const LocalNowExpect exp_after = ExpectedLocalNow();

  if (exp_before.date_serial != exp_after.date_serial || today_before.as_number() != today_after.as_number()) {
    GTEST_SKIP() << "local midnight crossed during the test; floor(NOW()) vs TODAY() is ambiguous for this run";
  }
  EXPECT_EQ(today_before.as_number(), exp_before.date_serial);
  EXPECT_EQ(std::floor(now.as_number()), today_before.as_number());
}

TEST(BuiltinsToday, ZeroArgsArity) {
  const Value v = EvalSource("=TODAY(1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

// ---------------------------------------------------------------------------
// AREAS
// ---------------------------------------------------------------------------

TEST(BuiltinsAreas, SingleCellIsOne) {
  const Value v = EvalSource("=AREAS(A1)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1.0);
}

TEST(BuiltinsAreas, RangeIsOne) {
  const Value v = EvalSource("=AREAS(A1:B2)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1.0);
}

TEST(BuiltinsAreas, LiteralArgumentIsValueError) {
  // A numeric literal is not a reference.
  const Value v = EvalSource("=AREAS(1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsAreas, ArithmeticIsValueError) {
  const Value v = EvalSource("=AREAS(1+2)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsAreas, TooFewArgsIsValue) {
  const Value v = EvalSource("=AREAS()");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsAreas, TooManyArgsIsValue) {
  const Value v = EvalSource("=AREAS(A1,B2)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

// Excel's space-as-intersection operator: overlapping rectangles count as a
// single area. `A1:C3 B2:D4` overlaps at `B2:C3`, so AREAS reports 1.
TEST(BuiltinsAreas, IntersectingRangesIsOneArea) {
  const Value v = EvalSource("=AREAS(A1:C3 B2:D4)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1.0);
}

// Disjoint operands intersect to nothing -> Excel surfaces `#NULL!`.
TEST(BuiltinsAreas, DisjointRangesIsNullError) {
  const Value v = EvalSource("=AREAS(A1:B2 C3:D4)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Null);
}

// A spilled-range reference names one contiguous block, so it counts the
// same as the `RangeOp` that would cover it — directly and through a LET
// binding. Guards `=IF(AREAS(A1#)=1, ...)` style shape checks against
// surfacing `#VALUE!`.
TEST(BuiltinsAreas, SpilledRangeReferenceIsOneArea) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  Cell cell;
  cell.formula_text = "=SEQUENCE(3)";
  Arena arena;
  const Value anchor = evaluate_cell_for_recalc(wb, sheet, cell, 0U, 0U, default_registry(), arena).value;
  ASSERT_TRUE(anchor.is_number());
  ASSERT_NE(sheet.spill_region_at_anchor(0U, 0U), nullptr);

  const Value direct = EvalSourceIn("=AREAS(A1#)", wb, sheet);
  ASSERT_TRUE(direct.is_number()) << "kind=" << static_cast<int>(direct.kind());
  EXPECT_EQ(direct.as_number(), 1.0);

  const Value bound = EvalSourceIn("=LET(s, A1#, AREAS(s))", wb, sheet);
  ASSERT_TRUE(bound.is_number()) << "kind=" << static_cast<int>(bound.kind());
  EXPECT_EQ(bound.as_number(), 1.0);
}

// A spill reference to a cell that anchors no spill is no reference: AREAS answers #REF! and ISREF FALSE, directly
// and through a LET binding.
TEST(BuiltinsAreas, SpillReferenceToAPlainValueIsNoReference) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0U, 2U, Value::number(5.0));  // C1
  for (const char* src : {"=AREAS(C1#)", "=LET(s,C1#,AREAS(s))"}) {
    const Value v = EvalSourceIn(src, wb, sheet);
    ASSERT_TRUE(v.is_error()) << src;
    EXPECT_EQ(v.as_error(), ErrorCode::Ref) << src;
  }
  for (const char* src : {"=ISREF(C1#)", "=LET(s,C1#,ISREF(s))"}) {
    const Value v = EvalSourceIn(src, wb, sheet);
    ASSERT_TRUE(v.is_boolean()) << src;
    EXPECT_FALSE(v.as_boolean()) << src;
  }
}

// A range operator is evaluated before AREAS counts it: an undefined name as an endpoint is #NAME?.
TEST(BuiltinsAreas, UndefinedNameEndpointIsNameError) {
  const Value v = EvalSource("=AREAS(A1:NoSuchName)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Name);
  const Value box = EvalSource("=AREAS(A1:B2:C3)");
  ASSERT_TRUE(box.is_number());
  EXPECT_EQ(box.as_number(), 1.0);
}

// A spill reference to a blocked anchor is still a reference: AREAS counts one area and ISREF is TRUE, though the
// anchor reads #SPILL!.
TEST(BuiltinsAreas, SpillReferenceToABlockedAnchorIsOneArea) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 12U, "=SEQUENCE(3)")));  // M1
  wb.sheet(0).set_cell_value(1U, 12U, Value::number(9.0));                           // M2 blocks the spill
  ASSERT_TRUE(static_cast<bool>(wb.ensure_calculated(default_registry())));
  Sheet& sheet = wb.sheet(0);
  ASSERT_TRUE(sheet.blocked_spill_footprint_at(0U, 12U).has_value());

  const Value areas = EvalSourceIn("=AREAS(M1#)", wb, sheet);
  ASSERT_TRUE(areas.is_number()) << "kind=" << static_cast<int>(areas.kind());
  EXPECT_EQ(areas.as_number(), 1.0);
  const Value isref = EvalSourceIn("=ISREF(M1#)", wb, sheet);
  ASSERT_TRUE(isref.is_boolean()) << "kind=" << static_cast<int>(isref.kind());
  EXPECT_TRUE(isref.as_boolean());
}

// A spill reference to a blocked anchor is the anchor cell alone, which holds #SPILL!: reference readers see one
// cell, value readers see its error.
TEST(BuiltinsAreas, SpillReferenceToABlockedAnchorIsTheAnchorCell) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 12U, "=SEQUENCE(3)")));  // M1
  wb.sheet(0).set_cell_value(1U, 12U, Value::number(9.0));                           // M2 blocks the spill
  wb.sheet(0).set_cell_value(0U, 0U, Value::number(1.0));                            // A1
  ASSERT_TRUE(static_cast<bool>(wb.ensure_calculated(default_registry())));
  Sheet& sheet = wb.sheet(0);
  ASSERT_TRUE(sheet.blocked_spill_footprint_at(0U, 12U).has_value());

  struct Row {
    const char* formula;
    double number;
  };
  for (const Row& row : {Row{"=ROWS(M1#)", 1.0}, Row{"=COLUMNS(M1#)", 1.0}, Row{"=ROW(M1#)", 1.0},
                         Row{"=COLUMN(M1#)", 13.0}, Row{"=CELL(\"row\",M1#)", 1.0}, Row{"=SUBTOTAL(103,M1#)", 1.0},
                         Row{"=LET(s,M1#,AREAS(s))", 1.0}, Row{"=LET(s,M1#,ROWS(s))", 1.0}}) {
    const Value v = EvalSourceIn(row.formula, wb, sheet);
    ASSERT_TRUE(v.is_number()) << row.formula << " kind=" << static_cast<int>(v.kind());
    EXPECT_EQ(v.as_number(), row.number) << row.formula;
  }
  for (const char* formula : {"=LET(s,M1#,ISREF(s))", "=ISREF((M1#,A1))"}) {
    const Value v = EvalSourceIn(formula, wb, sheet);
    ASSERT_TRUE(v.is_boolean()) << formula << " kind=" << static_cast<int>(v.kind());
    EXPECT_TRUE(v.as_boolean()) << formula;
  }
  const Value address = EvalSourceIn("=CELL(\"address\",M1#)", wb, sheet);
  ASSERT_TRUE(address.is_text()) << "kind=" << static_cast<int>(address.kind());
  EXPECT_EQ(address.as_text(), "$M$1");
  for (const char* formula : {"=SUBTOTAL(109,M1#)", "=M1#"}) {
    const Value v = EvalSourceIn(formula, wb, sheet);
    ASSERT_TRUE(v.is_error()) << formula << " kind=" << static_cast<int>(v.kind());
    EXPECT_EQ(v.as_error(), ErrorCode::Spill) << formula;
  }
}

// A reader of a blocked anchor's spill reference follows the anchor through recalculation: clearing the blocker
// lets the spill commit and the reader sees the whole region; blocking it again brings back the anchor cell.
TEST(BuiltinsAreas, ReaderOfABlockedAnchorFollowsTheBlockerOnRecalc) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 12U, "=SEQUENCE(3)")));        // M1
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 12U, Value::number(9.0))));      // M2 blocks the spill
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 14U, "=ROWS(M1#)")));          // O1
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 14U, "=SUBTOTAL(103,M1#)")));  // O2
  const FunctionRegistry& registry = default_registry();
  const auto number_at = [&wb](std::uint32_t row, std::uint32_t col) {
    const Value v = wb.sheet(0).resolve_cell_value(row, col);
    return v.is_number() ? v.as_number() : -1.0;
  };

  ASSERT_TRUE(static_cast<bool>(wb.recalc(registry)));
  ASSERT_TRUE(wb.sheet(0).blocked_spill_footprint_at(0U, 12U).has_value());
  EXPECT_EQ(number_at(0U, 14U), 1.0);
  EXPECT_EQ(number_at(1U, 14U), 1.0);

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 12U, Value::blank())));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(registry)));
  ASSERT_FALSE(wb.sheet(0).blocked_spill_footprint_at(0U, 12U).has_value());
  EXPECT_EQ(number_at(0U, 14U), 3.0);
  EXPECT_EQ(number_at(1U, 14U), 3.0);

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 12U, Value::number(9.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(registry)));
  ASSERT_TRUE(wb.sheet(0).blocked_spill_footprint_at(0U, 12U).has_value());
  EXPECT_EQ(number_at(0U, 14U), 1.0);
  EXPECT_EQ(number_at(1U, 14U), 1.0);
}

// A LET binding is transparent to the structural count: the bound source AST
// decides the answer, not the opaque `NameRef` wrapper.
TEST(BuiltinsAreas, LetBoundRangeCountsItsSourceShape) {
  const Value single = EvalSource("=LET(r, A1:B2, AREAS(r))");
  ASSERT_TRUE(single.is_number()) << "kind=" << static_cast<int>(single.kind());
  EXPECT_EQ(single.as_number(), 1.0);

  const Value picked = EvalSource("=LET(r, CHOOSE(2, A1:B2, (C1,D1)), AREAS(r))");
  ASSERT_TRUE(picked.is_number()) << "kind=" << static_cast<int>(picked.kind());
  EXPECT_EQ(picked.as_number(), 2.0);
}

TEST(BuiltinsMiscSequence, RowsSnapToNearInteger) {
  const Value v = EvalSource("=ROWS(SEQUENCE(2.9999999))");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 3.0);
}

TEST(BuiltinsMiscSequence, ColsSnapToNearInteger) {
  const Value v = EvalSource("=COLUMNS(SEQUENCE(1,2.9999999))");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 3.0);
}

TEST(BuiltinsMiscRandArray, RowsSnapToNearInteger) {
  const Value v = EvalSource("=ROWS(RANDARRAY(2.9999999))");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 3.0);
}

TEST(BuiltinsMiscRandArray, ColsSnapToNearInteger) {
  const Value v = EvalSource("=COLUMNS(RANDARRAY(1,2.9999999))");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 3.0);
}

// An omitted SEQUENCE / RANDARRAY slot takes its documented default; a blank
// reference coerces to 0.
void ExpectNumberGrid(const Value& v, std::uint32_t rows, std::uint32_t cols, std::initializer_list<double> expected,
                      std::string_view formula) {
  if (rows == 1U && cols == 1U && !v.is_array()) {
    ASSERT_TRUE(v.is_number()) << formula << ": " << v.debug_to_string();
    EXPECT_EQ(v.as_number(), *expected.begin()) << formula;
    return;
  }
  ASSERT_TRUE(v.is_array()) << formula << ": " << v.debug_to_string();
  ASSERT_EQ(v.as_array_rows(), rows) << formula;
  ASSERT_EQ(v.as_array_cols(), cols) << formula;
  std::size_t i = 0;
  for (const double e : expected) {
    ASSERT_TRUE(v.as_array_cells()[i].is_number()) << formula << " cell " << i;
    EXPECT_EQ(v.as_array_cells()[i].as_number(), e) << formula << " cell " << i;
    ++i;
  }
}

TEST(BuiltinsMiscSequence, OmittedArgumentsTakeDefaults) {
  ExpectNumberGrid(EvalSource("=SEQUENCE(2,,5)"), 2U, 1U, {5.0, 6.0}, "=SEQUENCE(2,,5)");
  ExpectNumberGrid(EvalSource("=SEQUENCE(2,,5,)"), 2U, 1U, {5.0, 6.0}, "=SEQUENCE(2,,5,)");
  ExpectNumberGrid(EvalSource("=SEQUENCE(,2)"), 1U, 2U, {1.0, 2.0}, "=SEQUENCE(,2)");
  ExpectNumberGrid(EvalSource("=SEQUENCE(2,2,,3)"), 2U, 2U, {1.0, 4.0, 7.0, 10.0}, "=SEQUENCE(2,2,,3)");
  ExpectNumberGrid(EvalSource("=SEQUENCE(1,1,,)"), 1U, 1U, {1.0}, "=SEQUENCE(1,1,,)");
}

TEST(BuiltinsMiscSequence, OmittedArgumentsSizeTheShape) {
  const Value rows = EvalSource("=ROWS(SEQUENCE(2,,5))");
  ASSERT_TRUE(rows.is_number());
  EXPECT_EQ(rows.as_number(), 2.0);
  const Value cols = EvalSource("=COLUMNS(SEQUENCE(,2))");
  ASSERT_TRUE(cols.is_number());
  EXPECT_EQ(cols.as_number(), 2.0);
}

TEST(BuiltinsMiscSequence, BlankReferenceColumnsIsCalc) {
  const Workbook wb = Workbook::create();
  const Value v = EvalSourceIn("=SEQUENCE(2,A99)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error()) << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::Calc);
}

TEST(BuiltinsMiscRandArray, OmittedArgumentsTakeDefaults) {
  ExpectNumberGrid(EvalSource("=RANDARRAY(2,,1,1)"), 2U, 1U, {1.0, 1.0}, "=RANDARRAY(2,,1,1)");
  ExpectNumberGrid(EvalSource("=RANDARRAY(,2,1,1)"), 1U, 2U, {1.0, 1.0}, "=RANDARRAY(,2,1,1)");
  // Omitted min / max are 0 / 1, so a whole-number draw is 0 or 1.
  const Value drawn = EvalSource("=RANDARRAY(1,1,,,TRUE)");
  const Value whole = drawn.is_array() ? drawn.as_array_cells()[0] : drawn;
  ASSERT_TRUE(whole.is_number()) << drawn.debug_to_string();
  EXPECT_TRUE(whole.as_number() == 0.0 || whole.as_number() == 1.0) << whole.as_number();
}

TEST(BuiltinsMiscRandArray, OmittedMaxIsOneBelowMin) {
  const Value v = EvalSource("=RANDARRAY(1,1,5,,TRUE)");
  ASSERT_TRUE(v.is_error()) << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsSequence, AnElementPastTheDoubleRangeIsNum) {
  const Value v = EvalSource("=SEQUENCE(3,1,0,9.5E307)");
  ASSERT_TRUE(v.is_array() && v.as_array_rows() == 3U && v.as_array_cols() == 1U) << v.debug_to_string();
  EXPECT_EQ(v.as_array_cells()[1].as_number(), 9.5e307);
  ASSERT_TRUE(v.as_array_cells()[2].is_error()) << v.debug_to_string();
  EXPECT_EQ(v.as_array_cells()[2].as_error(), ErrorCode::Num);
}

// CELL reads whole columns and rows at their top-left cell.
TEST(BuiltinsCell, WholeAxisReferenceReadsItsTopLeftCell) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0U, 0U, Value::number(4.0));
  const Value address = EvalSourceIn("=CELL(\"address\",A:A)", wb, sheet);
  ASSERT_TRUE(address.is_text()) << address.debug_to_string();
  EXPECT_EQ(address.as_text(), "$A$1");
  const std::pair<const char*, double> cases[] = {
      {"=CELL(\"col\",B:D)", 2.0}, {"=CELL(\"row\",3:3)", 3.0}, {"=CELL(\"contents\",A:A)", 4.0}};
  for (const auto& [formula, expected] : cases) {
    const Value v = EvalSourceIn(formula, wb, sheet);
    ASSERT_TRUE(v.is_number()) << formula;
    EXPECT_EQ(v.as_number(), expected) << formula;
  }
}

}  // namespace
}  // namespace eval
}  // namespace formulon
