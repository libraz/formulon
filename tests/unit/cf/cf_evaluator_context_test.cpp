// Conditional-format evaluator tests: expression, context-aware operands, and time periods.

#include <cstdint>
#include <optional>
#include <string>
#include <utility>
#include <vector>

#include "calc_settings.h"
#include "cell.h"
#include "cf/cf_evaluator.h"
#include "cf/cf_helpers.h"
#include "cf/cf_types.h"
#include "cf_evaluator_fixtures.h"
#include "eval/eval_context.h"
#include "eval/eval_profile_scope.h"
#include "eval/eval_state.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "excel_profile.h"
#include "gtest/gtest.h"
#include "sheet.h"
#include "utils/arena.h"
#include "utils/date_time.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"
namespace formulon::cf {
namespace {

using test::At;
using test::CFEvalHarness;
using test::MakeRange;
using test::MakeRule;
using test::PopulateLinearPopulation;
using test::RGB;
using test::SqrefContext;
using test::TwoStopMinMax;

// The context-aware overload routes Expression rules through
// `helpers::parse_shift_evaluate`, which must canonicalise Excel's
// `_xlfn.` / `_xlpm.` storage prefixes before parsing (see cf_helpers.cpp)
// -- the CF-rule ingestion path does not go through the defined-names
// reader's own stripping, so it needs its own.
TEST(CFEvaluator, ExpressionRuleAcceptsXlfnPrefixedFunction) {
  Workbook wb = Workbook::create_empty();
  Sheet& s = wb.sheet(wb.add_sheet("Sheet1"));
  eval::EvalState state;
  eval::EvalContext eval_ctx(wb, s, state);
  Arena arena;
  const eval::FunctionRegistry& registry = eval::default_registry();

  CFRule r = MakeRule(RuleType::Expression);
  r.formula1 = "_xlfn.LET(_xlpm.x,TRUE,_xlpm.x)";

  CFEvalContext ctx;
  ctx.anchor = CellAddress{0U, 0U};
  ctx.target = CellAddress{0U, 0U};
  ctx.arena = &arena;
  ctx.registry = &registry;
  ctx.eval_ctx = &eval_ctx;

  EXPECT_TRUE(match_rule(r, Value::blank(), ctx));
}

TEST(CFEvaluator, StoredExpressionQualifiedBuiltinDoesNotMatch) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name_scoped("SUM", "LAMBDA(x,x+100)", 0)));

  ConditionalFormat block;
  block.sqref.push_back(MakeRange(0U, 0U, 0U, 0U));
  CFRule rule = MakeRule(RuleType::Expression);
  rule.formula1 = "Sheet1!SUM(7)";
  block.rules.push_back(std::move(rule));
  sheet.mutable_conditional_formats().push_back(std::move(block));

  Arena arena;
  eval::EvalState state;
  eval::EvalContext eval_ctx(wb, sheet, state);
  CFHost host;
  host.arena = &arena;
  host.registry = &eval::default_registry();
  host.eval_ctx = &eval_ctx;
  EXPECT_TRUE(evaluate_cf_at(sheet, At(0U, 0U), host).empty());
}

// A relative name body is read from each target cell: RAll = Sheet1!A1 names C3 at C3 and E7 at E7.
TEST(CFEvaluator, ExpressionRelativeNameReadsFromEachTargetCell) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  for (std::uint32_t row = 0; row < 12; ++row) {
    for (std::uint32_t col = 0; col < 8; ++col) {
      wb.set_cell_value(0, row, col, Value::number((row + 1) * 100.0 + (col + 1)));
    }
  }
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("RAll", "Sheet1!A1")));

  ConditionalFormat block;
  block.sqref.push_back(MakeRange(2U, 2U, 6U, 4U));  // C3:E7
  CFRule rule = MakeRule(RuleType::Expression);
  rule.formula1 = "RAll>500";
  block.rules.push_back(std::move(rule));
  sheet.mutable_conditional_formats().push_back(std::move(block));

  Arena arena;
  eval::EvalState state;
  eval::EvalContext eval_ctx(wb, sheet, state);
  CFHost host;
  host.arena = &arena;
  host.registry = &eval::default_registry();
  host.eval_ctx = &eval_ctx;
  for (std::uint32_t row = 2; row <= 6; ++row) {
    for (std::uint32_t col = 2; col <= 4; ++col) {
      SCOPED_TRACE(testing::Message() << "row " << row << " col " << col);
      EXPECT_EQ(evaluate_cf_at(sheet, At(row, col), host).empty(), row < 4);
    }
  }
}

// ---------------------------------------------------------------------------
// Context-aware overload: Expression rules and CellIs with non-literal
// formula1 / formula2.
// ---------------------------------------------------------------------------

TEST(CFEvaluator, ExpressionRuleLiteralTrueMatches) {
  CFEvalHarness harness;
  CFRule r = MakeRule(RuleType::Expression);
  r.formula1 = "TRUE";
  EXPECT_TRUE(match_rule(r, Value::number(0.0), harness.context(At(0, 0), At(0, 0))));
}

TEST(CFEvaluator, ExpressionRuleLiteralFalseDoesNotMatch) {
  CFEvalHarness harness;
  CFRule r = MakeRule(RuleType::Expression);
  r.formula1 = "FALSE";
  EXPECT_FALSE(match_rule(r, Value::number(0.0), harness.context(At(0, 0), At(0, 0))));
}

TEST(CFEvaluator, ExpressionRuleNonZeroNumberMatches) {
  CFEvalHarness harness;
  CFRule r = MakeRule(RuleType::Expression);
  r.formula1 = "1";
  EXPECT_TRUE(match_rule(r, Value::number(0.0), harness.context(At(0, 0), At(0, 0))));
}

TEST(CFEvaluator, ExpressionRuleZeroNumberDoesNotMatch) {
  CFEvalHarness harness;
  CFRule r = MakeRule(RuleType::Expression);
  r.formula1 = "0";
  EXPECT_FALSE(match_rule(r, Value::number(1.0), harness.context(At(0, 0), At(0, 0))));
}

TEST(CFEvaluator, ExpressionRuleArithmeticComparison) {
  CFEvalHarness harness;
  harness.sheet.set_cell_value(0, 0, Value::number(15.0));  // A1 = 15
  CFRule r = MakeRule(RuleType::Expression);
  r.formula1 = "A1>10";
  EXPECT_TRUE(match_rule(r, Value::number(0.0), harness.context(At(0, 0), At(0, 0))));
}

TEST(CFEvaluator, ExpressionRuleRelativeReferenceShiftsToTargetRow) {
  // Anchor at A1, target at A4. Formula `=A1>10` shifts to `=A4>10`.
  CFEvalHarness harness;
  harness.sheet.set_cell_value(0, 0, Value::number(5.0));   // A1
  harness.sheet.set_cell_value(3, 0, Value::number(15.0));  // A4
  CFRule r = MakeRule(RuleType::Expression);
  r.formula1 = "A1>10";
  EXPECT_TRUE(match_rule(r, Value::number(0.0), harness.context(At(0, 0), At(3, 0))));
}

TEST(CFEvaluator, ExpressionRuleRelativeReferenceShiftsToTargetColumn) {
  CFEvalHarness harness;
  harness.sheet.set_cell_value(0, 0, Value::number(5.0));   // A1
  harness.sheet.set_cell_value(0, 2, Value::number(20.0));  // C1
  CFRule r = MakeRule(RuleType::Expression);
  r.formula1 = "A1>10";
  EXPECT_TRUE(match_rule(r, Value::number(0.0), harness.context(At(0, 0), At(0, 2))));
}

TEST(CFEvaluator, UncachedFormulaHelperKeepsTextResultInCallerArena) {
  CFEvalHarness harness;
  CFEvalContext ctx = harness.context(At(0U, 0U), At(0U, 0U));

  Value text = helpers::parse_shift_evaluate("\"hello\"&\" world\"", ctx);
  ASSERT_TRUE(text.is_text());
  EXPECT_EQ(text.as_text(), "hello world");
  EXPECT_GT(harness.arena.bytes_used(), 0U);

  const std::size_t used_after_text = harness.arena.bytes_used();
  Value number = helpers::parse_shift_evaluate("1+2", ctx);
  ASSERT_TRUE(number.is_number());
  EXPECT_EQ(number.as_number(), 3.0);
  EXPECT_GE(harness.arena.bytes_used(), used_after_text);
  EXPECT_EQ(text.as_text(), "hello world");
}

TEST(CFEvaluator, ExpressionRuleAbsoluteReferenceLocksAtAnchor) {
  // `$A$1>10` always reads A1, regardless of target.
  CFEvalHarness harness;
  harness.sheet.set_cell_value(0, 0, Value::number(15.0));  // A1
  harness.sheet.set_cell_value(0, 5, Value::number(0.0));   // F1
  CFRule r = MakeRule(RuleType::Expression);
  r.formula1 = "$A$1>10";
  EXPECT_TRUE(match_rule(r, Value::number(0.0), harness.context(At(0, 0), At(0, 5))));
}

TEST(CFEvaluator, ExpressionRuleErrorResultDoesNotMatch) {
  CFEvalHarness harness;
  CFRule r = MakeRule(RuleType::Expression);
  r.formula1 = "1/0";  // produces #DIV/0!
  EXPECT_FALSE(match_rule(r, Value::number(0.0), harness.context(At(0, 0), At(0, 0))));
}

TEST(CFEvaluator, ExpressionRuleTextResultDoesNotMatch) {
  // Excel's expression-rule truthiness rejects text — only bool / number trigger.
  CFEvalHarness harness;
  CFRule r = MakeRule(RuleType::Expression);
  r.formula1 = "\"yes\"";
  EXPECT_FALSE(match_rule(r, Value::number(0.0), harness.context(At(0, 0), At(0, 0))));
}

TEST(CFEvaluator, ExpressionRuleParseFailureDoesNotMatch) {
  CFEvalHarness harness;
  CFRule r = MakeRule(RuleType::Expression);
  r.formula1 = "(((";
  EXPECT_FALSE(match_rule(r, Value::number(0.0), harness.context(At(0, 0), At(0, 0))));
}

TEST(CFEvaluator, ExpressionRuleMissingFormulaDoesNotMatch) {
  CFEvalHarness harness;
  CFRule r = MakeRule(RuleType::Expression);
  // formula1 unset
  EXPECT_FALSE(match_rule(r, Value::number(0.0), harness.context(At(0, 0), At(0, 0))));
}

TEST(CFEvaluator, ExpressionRuleOutOfBoundsShiftDoesNotMatch) {
  // Anchor at A1, target at A1 with delta = (-1, 0) is impossible
  // (target above anchor by one row would land on row 0 = okay).
  // Pick a formula referencing A1 with anchor at B5 and target at A1
  // → delta = (-4, -1). Shift A1 by (-4, -1) goes out of bounds.
  CFEvalHarness harness;
  CFRule r = MakeRule(RuleType::Expression);
  r.formula1 = "A1>10";
  // The shifted ref becomes #REF!; comparison `(#REF!)>10` propagates
  // an error, which is not truthy.
  EXPECT_FALSE(match_rule(r, Value::number(0.0), harness.context(At(4, 1), At(0, 0))));
}

// ---------------------------------------------------------------------------
// CellIs with non-literal operand
// ---------------------------------------------------------------------------

TEST(CFEvaluator, CellIsEvaluatesReferenceOperand) {
  // CellIs Equal `=A1`, with A1 = 10. Cell value = 10 → matches.
  CFEvalHarness harness;
  harness.sheet.set_cell_value(0, 0, Value::number(10.0));  // A1
  CFRule r = MakeRule(RuleType::CellIs);
  r.op = CellIsOperator::Equal;
  r.formula1 = "A1";
  EXPECT_TRUE(match_rule(r, Value::number(10.0), harness.context(At(0, 0), At(0, 0))));
  EXPECT_FALSE(match_rule(r, Value::number(11.0), harness.context(At(0, 0), At(0, 0))));
}

TEST(CFEvaluator, CellIsEvaluatesArithmeticOperand) {
  CFEvalHarness harness;
  CFRule r = MakeRule(RuleType::CellIs);
  r.op = CellIsOperator::LessThan;
  r.formula1 = "10*2";  // = 20
  EXPECT_TRUE(match_rule(r, Value::number(15.0), harness.context(At(0, 0), At(0, 0))));
  EXPECT_FALSE(match_rule(r, Value::number(25.0), harness.context(At(0, 0), At(0, 0))));
}

TEST(CFEvaluator, CellIsBetweenWithReferenceOperands) {
  CFEvalHarness harness;
  harness.sheet.set_cell_value(0, 0, Value::number(5.0));   // A1
  harness.sheet.set_cell_value(0, 1, Value::number(10.0));  // B1
  CFRule r = MakeRule(RuleType::CellIs);
  r.op = CellIsOperator::Between;
  r.formula1 = "A1";
  r.formula2 = "B1";
  EXPECT_TRUE(match_rule(r, Value::number(7.5), harness.context(At(0, 0), At(0, 0))));
  EXPECT_FALSE(match_rule(r, Value::number(11.0), harness.context(At(0, 0), At(0, 0))));
}

TEST(CFEvaluator, CellIsReadsALiteralOperand) {
  CFEvalHarness harness;
  CFRule r = MakeRule(RuleType::CellIs);
  r.op = CellIsOperator::Equal;
  r.formula1 = "42";
  EXPECT_TRUE(match_rule(r, Value::number(42.0), harness.context(At(0, 0), At(0, 0))));
  EXPECT_FALSE(match_rule(r, Value::number(43.0), harness.context(At(0, 0), At(0, 0))));
}

TEST(CFEvaluator, CellIsQuotedOperandIsOneLiteralOnlyWhenItsInnerQuotesPairUp) {
  CFEvalHarness harness;
  CFRule r = MakeRule(RuleType::CellIs);
  r.op = CellIsOperator::Equal;
  // A concatenation that opens and closes with a quote is a formula: it compares with "ab".
  r.formula1 = "\"a\"&\"b\"";
  EXPECT_TRUE(match_rule(r, Value::text("ab"), harness.context(At(0, 0), At(0, 0))));
  EXPECT_FALSE(match_rule(r, Value::text("a\"&\"b"), harness.context(At(0, 0), At(0, 0))));
  // A doubled quote stays inside the literal.
  r.formula1 = "\"a\"\"b\"";
  EXPECT_TRUE(match_rule(r, Value::text("a\"b"), harness.context(At(0, 0), At(0, 0))));
  EXPECT_FALSE(match_rule(r, Value::text("ab"), harness.context(At(0, 0), At(0, 0))));
}

TEST(CFEvaluator, CellIsReferenceShiftsWithTarget) {
  // CellIs with `A1` operand, anchor at A1, target at A2 → operand is A2.
  CFEvalHarness harness;
  harness.sheet.set_cell_value(1, 0, Value::number(50.0));  // A2
  CFRule r = MakeRule(RuleType::CellIs);
  r.op = CellIsOperator::Equal;
  r.formula1 = "A1";
  EXPECT_TRUE(match_rule(r, Value::number(50.0), harness.context(At(0, 0), At(1, 0))));
}

TEST(CFEvaluator, BlanksErrorsAndTextRulesMatchThroughTheContext) {
  CFEvalHarness harness;
  CFRule blanks = MakeRule(RuleType::ContainsBlanks);
  EXPECT_TRUE(match_rule(blanks, Value::blank(), harness.context(At(0, 0), At(0, 0))));
  EXPECT_FALSE(match_rule(blanks, Value::number(0.0), harness.context(At(0, 0), At(0, 0))));

  CFRule errors = MakeRule(RuleType::ContainsErrors);
  EXPECT_TRUE(match_rule(errors, Value::error(ErrorCode::Div0), harness.context(At(0, 0), At(0, 0))));

  CFRule contains = MakeRule(RuleType::ContainsText);
  contains.text = "foo";
  contains.formula1 = "NOT(ISERROR(SEARCH(\"foo\",A1)))";
  harness.sheet.set_cell_value(0, 0, Value::text("foobar"));
  EXPECT_TRUE(match_rule(contains, Value::text("foobar"), harness.context(At(0, 0), At(0, 0))));
  harness.sheet.set_cell_value(0, 0, Value::text("bar"));
  EXPECT_FALSE(match_rule(contains, Value::text("bar"), harness.context(At(0, 0), At(0, 0))));
}

// ---------------------------------------------------------------------------
// TimePeriod
//
// Anchored at Wednesday 2024-03-13 throughout. Excel weekday semantics
// place that day at WEEKDAY=4 (Sun=1). The week therefore spans
// 2024-03-10 (Sun) through 2024-03-16 (Sat).
// ---------------------------------------------------------------------------

CFEvalContext PinnedContext(CFEvalHarness& harness, double today_serial) {
  CFEvalContext ctx = harness.context(At(0, 0), At(0, 0));
  ctx.today_serial = today_serial;
  return ctx;
}

double Serial(int year, unsigned month, unsigned day) {
  return date_time::serial_from_ymd(year, month, day);
}

// A date text reads as the stored FLOOR / MONTH coerce it (Mac Excel 365 ja-JP); other text does not match.
TEST(CFEvaluator, TimePeriodReadsADateTextAsItsDate) {
  const eval::ScopedEvalProfile scope(mac_365_ja_jp_profile());
  CFEvalHarness harness;
  CFRule today = MakeRule(RuleType::TimePeriod);
  today.time_period = TimePeriod::Today;
  const CFEvalContext ctx = PinnedContext(harness, Serial(2024, 3, 13));
  EXPECT_TRUE(match_rule(today, Value::text("2024/03/13"), ctx));
  EXPECT_FALSE(match_rule(today, Value::text("2024/03/12"), ctx));
  EXPECT_FALSE(match_rule(today, Value::text("abc"), ctx));
  EXPECT_FALSE(match_rule(today, Value::boolean(true), ctx));
  CFRule month = MakeRule(RuleType::TimePeriod);
  month.time_period = TimePeriod::ThisMonth;
  EXPECT_TRUE(match_rule(month, Value::text("2024/03/01"), ctx));
  EXPECT_FALSE(match_rule(month, Value::text("2024/01/13"), ctx));
}

// Blanks and errors rules draw by their stored formula (Mac Excel 365 ja-JP), here the complement of the type's test.
TEST(CFEvaluator, BlanksAndErrorsRulesDrawByTheStoredFormula) {
  CFEvalHarness harness;
  CFRule errors = MakeRule(RuleType::ContainsErrors);
  errors.formula1 = "NOT(ISERROR(A1))";
  CFRule blanks = MakeRule(RuleType::ContainsBlanks);
  blanks.formula1 = "NOT(LEN(TRIM(A1))=0)";
  harness.sheet.set_cell_value(0, 0, Value::error(ErrorCode::NA));
  EXPECT_FALSE(match_rule(errors, Value::error(ErrorCode::NA), harness.context(At(0, 0), At(0, 0))));
  harness.sheet.set_cell_value(0, 0, Value::number(1.0));
  EXPECT_TRUE(match_rule(errors, Value::number(1.0), harness.context(At(0, 0), At(0, 0))));
  EXPECT_TRUE(match_rule(blanks, Value::number(1.0), harness.context(At(0, 0), At(0, 0))));
  harness.sheet.set_cell_value(0, 0, Value::blank());
  EXPECT_FALSE(match_rule(blanks, Value::blank(), harness.context(At(0, 0), At(0, 0))));
  // Without a stored formula the type decides.
  errors.formula1.reset();
  EXPECT_FALSE(match_rule(errors, Value::number(1.0), harness.context(At(0, 0), At(0, 0))));
}

TEST(CFEvaluator, TimePeriodWithoutTodaySerialDoesNotMatch) {
  CFEvalHarness harness;
  CFRule r = MakeRule(RuleType::TimePeriod);
  r.time_period = TimePeriod::Today;
  // ctx.today_serial intentionally left as nullopt.
  EXPECT_FALSE(match_rule(r, Value::number(Serial(2024, 3, 13)), harness.context(At(0, 0), At(0, 0))));
}

TEST(CFEvaluator, TimePeriodMissingBucketDoesNotMatch) {
  CFEvalHarness harness;
  CFRule r = MakeRule(RuleType::TimePeriod);
  // r.time_period not set
  EXPECT_FALSE(match_rule(r, Value::number(Serial(2024, 3, 13)), PinnedContext(harness, Serial(2024, 3, 13))));
}

TEST(CFEvaluator, TimePeriodNonDateCellDoesNotMatch) {
  CFEvalHarness harness;
  CFRule r = MakeRule(RuleType::TimePeriod);
  r.time_period = TimePeriod::Today;
  const auto ctx = PinnedContext(harness, Serial(2024, 3, 13));
  EXPECT_FALSE(match_rule(r, Value::text("today"), ctx));
  EXPECT_FALSE(match_rule(r, Value::boolean(true), ctx));
  EXPECT_FALSE(match_rule(r, Value::error(ErrorCode::NA), ctx));
  EXPECT_FALSE(match_rule(r, Value::blank(), ctx));
}

TEST(CFEvaluator, TimePeriodTodayMatchesSameDay) {
  CFEvalHarness harness;
  CFRule r = MakeRule(RuleType::TimePeriod);
  r.time_period = TimePeriod::Today;
  const auto ctx = PinnedContext(harness, Serial(2024, 3, 13));
  EXPECT_TRUE(match_rule(r, Value::number(Serial(2024, 3, 13)), ctx));
  EXPECT_FALSE(match_rule(r, Value::number(Serial(2024, 3, 12)), ctx));
  EXPECT_FALSE(match_rule(r, Value::number(Serial(2024, 3, 14)), ctx));
}

TEST(CFEvaluator, TimePeriodTodayDropsTimeOfDayFraction) {
  // Cell carrying date + 0.75 (= 18:00) still matches Today.
  CFEvalHarness harness;
  CFRule r = MakeRule(RuleType::TimePeriod);
  r.time_period = TimePeriod::Today;
  const auto ctx = PinnedContext(harness, Serial(2024, 3, 13));
  EXPECT_TRUE(match_rule(r, Value::number(Serial(2024, 3, 13) + 0.75), ctx));
}

TEST(CFEvaluator, TimePeriodYesterdayMatchesPreviousDay) {
  CFEvalHarness harness;
  CFRule r = MakeRule(RuleType::TimePeriod);
  r.time_period = TimePeriod::Yesterday;
  const auto ctx = PinnedContext(harness, Serial(2024, 3, 13));
  EXPECT_TRUE(match_rule(r, Value::number(Serial(2024, 3, 12)), ctx));
  EXPECT_FALSE(match_rule(r, Value::number(Serial(2024, 3, 11)), ctx));
  EXPECT_FALSE(match_rule(r, Value::number(Serial(2024, 3, 13)), ctx));
}

TEST(CFEvaluator, TimePeriodTomorrowMatchesNextDay) {
  CFEvalHarness harness;
  CFRule r = MakeRule(RuleType::TimePeriod);
  r.time_period = TimePeriod::Tomorrow;
  const auto ctx = PinnedContext(harness, Serial(2024, 3, 13));
  EXPECT_TRUE(match_rule(r, Value::number(Serial(2024, 3, 14)), ctx));
  EXPECT_FALSE(match_rule(r, Value::number(Serial(2024, 3, 13)), ctx));
  EXPECT_FALSE(match_rule(r, Value::number(Serial(2024, 3, 15)), ctx));
}

TEST(CFEvaluator, TimePeriodLast7DaysSpansSixDaysBackThroughToday) {
  CFEvalHarness harness;
  CFRule r = MakeRule(RuleType::TimePeriod);
  r.time_period = TimePeriod::Last7Days;
  const auto ctx = PinnedContext(harness, Serial(2024, 3, 13));
  EXPECT_TRUE(match_rule(r, Value::number(Serial(2024, 3, 13)), ctx));
  EXPECT_TRUE(match_rule(r, Value::number(Serial(2024, 3, 7)), ctx));   // today - 6
  EXPECT_FALSE(match_rule(r, Value::number(Serial(2024, 3, 6)), ctx));  // today - 7
  EXPECT_FALSE(match_rule(r, Value::number(Serial(2024, 3, 14)), ctx));
}

TEST(CFEvaluator, TimePeriodThisWeekIsSundayThroughSaturday) {
  // 2024-03-13 is Wed. Week = 2024-03-10 (Sun) .. 2024-03-16 (Sat).
  CFEvalHarness harness;
  CFRule r = MakeRule(RuleType::TimePeriod);
  r.time_period = TimePeriod::ThisWeek;
  const auto ctx = PinnedContext(harness, Serial(2024, 3, 13));
  EXPECT_TRUE(match_rule(r, Value::number(Serial(2024, 3, 10)), ctx));   // Sun
  EXPECT_TRUE(match_rule(r, Value::number(Serial(2024, 3, 13)), ctx));   // Wed
  EXPECT_TRUE(match_rule(r, Value::number(Serial(2024, 3, 16)), ctx));   // Sat
  EXPECT_FALSE(match_rule(r, Value::number(Serial(2024, 3, 9)), ctx));   // prior Sat
  EXPECT_FALSE(match_rule(r, Value::number(Serial(2024, 3, 17)), ctx));  // next Sun
}

TEST(CFEvaluator, TimePeriodLastWeekIsPriorSundayThroughSaturday) {
  CFEvalHarness harness;
  CFRule r = MakeRule(RuleType::TimePeriod);
  r.time_period = TimePeriod::LastWeek;
  const auto ctx = PinnedContext(harness, Serial(2024, 3, 13));
  EXPECT_TRUE(match_rule(r, Value::number(Serial(2024, 3, 3)), ctx));    // Sun
  EXPECT_TRUE(match_rule(r, Value::number(Serial(2024, 3, 9)), ctx));    // Sat
  EXPECT_FALSE(match_rule(r, Value::number(Serial(2024, 3, 2)), ctx));   // 2 weeks back
  EXPECT_FALSE(match_rule(r, Value::number(Serial(2024, 3, 10)), ctx));  // this Sun
}

TEST(CFEvaluator, TimePeriodNextWeekIsFollowingSundayThroughSaturday) {
  CFEvalHarness harness;
  CFRule r = MakeRule(RuleType::TimePeriod);
  r.time_period = TimePeriod::NextWeek;
  const auto ctx = PinnedContext(harness, Serial(2024, 3, 13));
  EXPECT_TRUE(match_rule(r, Value::number(Serial(2024, 3, 17)), ctx));   // Sun
  EXPECT_TRUE(match_rule(r, Value::number(Serial(2024, 3, 23)), ctx));   // Sat
  EXPECT_FALSE(match_rule(r, Value::number(Serial(2024, 3, 16)), ctx));  // this Sat
  EXPECT_FALSE(match_rule(r, Value::number(Serial(2024, 3, 24)), ctx));  // 2 weeks ahead
}

TEST(CFEvaluator, TimePeriodThisMonthMatchesSameYearAndMonth) {
  CFEvalHarness harness;
  CFRule r = MakeRule(RuleType::TimePeriod);
  r.time_period = TimePeriod::ThisMonth;
  const auto ctx = PinnedContext(harness, Serial(2024, 3, 13));
  EXPECT_TRUE(match_rule(r, Value::number(Serial(2024, 3, 1)), ctx));
  EXPECT_TRUE(match_rule(r, Value::number(Serial(2024, 3, 31)), ctx));
  EXPECT_FALSE(match_rule(r, Value::number(Serial(2024, 2, 29)), ctx));
  EXPECT_FALSE(match_rule(r, Value::number(Serial(2024, 4, 1)), ctx));
  EXPECT_FALSE(match_rule(r, Value::number(Serial(2023, 3, 13)), ctx));  // same month, prior year
}

TEST(CFEvaluator, TimePeriodLastMonthHandlesYearBoundary) {
  CFEvalHarness harness;
  CFRule r = MakeRule(RuleType::TimePeriod);
  r.time_period = TimePeriod::LastMonth;
  // today = 2024-01-15 → last month = 2023-12.
  const auto ctx = PinnedContext(harness, Serial(2024, 1, 15));
  EXPECT_TRUE(match_rule(r, Value::number(Serial(2023, 12, 1)), ctx));
  EXPECT_TRUE(match_rule(r, Value::number(Serial(2023, 12, 31)), ctx));
  EXPECT_FALSE(match_rule(r, Value::number(Serial(2024, 1, 1)), ctx));
  EXPECT_FALSE(match_rule(r, Value::number(Serial(2023, 11, 30)), ctx));
}

TEST(CFEvaluator, TimePeriodNextMonthHandlesYearBoundary) {
  CFEvalHarness harness;
  CFRule r = MakeRule(RuleType::TimePeriod);
  r.time_period = TimePeriod::NextMonth;
  // today = 2024-12-15 → next month = 2025-01.
  const auto ctx = PinnedContext(harness, Serial(2024, 12, 15));
  EXPECT_TRUE(match_rule(r, Value::number(Serial(2025, 1, 1)), ctx));
  EXPECT_TRUE(match_rule(r, Value::number(Serial(2025, 1, 31)), ctx));
  EXPECT_FALSE(match_rule(r, Value::number(Serial(2024, 12, 31)), ctx));
  EXPECT_FALSE(match_rule(r, Value::number(Serial(2025, 2, 1)), ctx));
}

// Serial 60 is the last day of February 1900; the calendar starts in January 1900 and ends in December 9999.
TEST(CFEvaluator, TimePeriodMonthsAtTheEndsOfTheCalendar) {
  struct Case {
    TimePeriod period;
    double today;
    std::vector<double> in;
    std::vector<double> out;
  };
  constexpr double kLast = date_time::kMaxSerial1900;
  const Case cases[] = {
      {TimePeriod::ThisMonth, 60.0, {32.0, 59.0, 60.0}, {31.0, 61.0}},
      {TimePeriod::LastMonth, 60.0, {1.0, 31.0}, {32.0, 60.0}},
      {TimePeriod::NextMonth, 60.0, {61.0, 91.0}, {60.0, 92.0}},
      {TimePeriod::LastMonth, 61.0, {32.0, 60.0}, {31.0, 61.0}},
      {TimePeriod::ThisMonth, 1.0, {1.0, 31.0}, {32.0}},
      {TimePeriod::LastMonth, 1.0, {}, {1.0, 31.0}},
      {TimePeriod::NextMonth, 1.0, {32.0, 60.0}, {31.0, 61.0}},
      {TimePeriod::ThisMonth, kLast, {kLast - 30.0, kLast}, {kLast - 31.0}},
      {TimePeriod::LastMonth, kLast, {kLast - 60.0, kLast - 31.0}, {kLast - 61.0, kLast - 30.0}},
      {TimePeriod::NextMonth, kLast, {}, {kLast - 30.0, kLast}},
  };
  CFEvalHarness harness;
  CFRule r = MakeRule(RuleType::TimePeriod);
  for (const Case& c : cases) {
    r.time_period = c.period;
    const auto ctx = PinnedContext(harness, c.today);
    for (const double serial : c.in) {
      EXPECT_TRUE(match_rule(r, Value::number(serial), ctx)) << "today " << c.today << " cell " << serial;
    }
    for (const double serial : c.out) {
      EXPECT_FALSE(match_rule(r, Value::number(serial), ctx)) << "today " << c.today << " cell " << serial;
    }
  }
}

double Date1904Serial(int year, unsigned month, unsigned day) {
  return date_time::serial_from_ymd(year, month, day, /*date1904=*/true);
}

// Same anchor and boundary assertions as `TimePeriodThisWeekIsSundayThroughSaturday`,
// but with every serial encoded under the 1904 system and the context's
// `EvalContext` carrying that epoch. A decode that silently assumed 1900
// would land on the wrong civil date and miss these boundaries.
TEST(CFEvaluator, TimePeriodThisWeekHonorsDate1904Epoch) {
  CFEvalHarness harness;
  eval::EvalContext date1904_ctx = harness.eval_ctx.with_date1904(true);
  CFRule r = MakeRule(RuleType::TimePeriod);
  r.time_period = TimePeriod::ThisWeek;
  CFEvalContext ctx = PinnedContext(harness, Date1904Serial(2024, 3, 13));
  ctx.eval_ctx = &date1904_ctx;
  EXPECT_TRUE(match_rule(r, Value::number(Date1904Serial(2024, 3, 10)), ctx));   // Sun
  EXPECT_TRUE(match_rule(r, Value::number(Date1904Serial(2024, 3, 16)), ctx));   // Sat
  EXPECT_FALSE(match_rule(r, Value::number(Date1904Serial(2024, 3, 9)), ctx));   // prior Sat
  EXPECT_FALSE(match_rule(r, Value::number(Date1904Serial(2024, 3, 17)), ctx));  // next Sun
}

// Same as `TimePeriodThisMonthMatchesSameYearAndMonth`, under the 1904
// epoch: the month boundary at 2024-02-29/2024-03-01 only lands correctly
// if the decode reads the epoch the caller encoded with.
TEST(CFEvaluator, TimePeriodThisMonthHonorsDate1904Epoch) {
  CFEvalHarness harness;
  eval::EvalContext date1904_ctx = harness.eval_ctx.with_date1904(true);
  CFRule r = MakeRule(RuleType::TimePeriod);
  r.time_period = TimePeriod::ThisMonth;
  CFEvalContext ctx = PinnedContext(harness, Date1904Serial(2024, 3, 13));
  ctx.eval_ctx = &date1904_ctx;
  EXPECT_TRUE(match_rule(r, Value::number(Date1904Serial(2024, 3, 1)), ctx));
  EXPECT_TRUE(match_rule(r, Value::number(Date1904Serial(2024, 3, 31)), ctx));
  EXPECT_FALSE(match_rule(r, Value::number(Date1904Serial(2024, 2, 29)), ctx));
  EXPECT_FALSE(match_rule(r, Value::number(Date1904Serial(2024, 4, 1)), ctx));
}

// ---------------------------------------------------------------------------
// DuplicateValues / UniqueValues
// ---------------------------------------------------------------------------

// Relative formulas anchor at the top-left of the sqref bounding box, which
// need not lie in the first range (or in any range).
TEST(CFEvaluator, ExpressionRuleAnchorsAtSqrefBoundingBox) {
  CFEvalHarness harness;
  ConditionalFormat block;
  block.sqref.push_back(MakeRange(4U, 3U, 5U, 3U));  // D5:D6
  block.sqref.push_back(MakeRange(1U, 1U, 2U, 1U));  // B2:B3
  CFRule rule = MakeRule(RuleType::Expression);
  rule.formula1 = "B2=\"x\"";  // anchor B2: each cell tests itself
  block.rules.push_back(std::move(rule));
  harness.sheet.mutable_conditional_formats().push_back(std::move(block));
  harness.sheet.set_cell_value(1, 1, Value::text("x"));  // B2
  harness.sheet.set_cell_value(4, 3, Value::text("x"));  // D5

  CFHost host;
  host.arena = &harness.arena;
  host.registry = &eval::default_registry();
  host.eval_ctx = &harness.eval_ctx;
  EXPECT_FALSE(evaluate_cf_at(harness.sheet, At(1U, 1U), host).empty());  // B2
  EXPECT_TRUE(evaluate_cf_at(harness.sheet, At(2U, 1U), host).empty());   // B3
  EXPECT_FALSE(evaluate_cf_at(harness.sheet, At(4U, 3U), host).empty());  // D5
  EXPECT_TRUE(evaluate_cf_at(harness.sheet, At(5U, 3U), host).empty());   // D6
}

TEST(CFEvaluator, SqrefAnchorIsBoundingBoxTopLeft) {
  EXPECT_EQ(sqref_anchor({}), (CellAddress{0U, 0U}));
  EXPECT_EQ(sqref_anchor({MakeRange(4U, 3U, 5U, 3U), MakeRange(1U, 1U, 2U, 1U)}), (CellAddress{1U, 1U}));
  EXPECT_EQ(sqref_anchor({MakeRange(4U, 1U, 5U, 1U), MakeRange(1U, 3U, 2U, 3U)}), (CellAddress{1U, 1U}));
  EXPECT_EQ(sqref_anchor({MakeRange(2U, 5U, 3U, 5U), MakeRange(5U, 1U, 6U, 1U), MakeRange(1U, 3U, 2U, 3U)}),
            (CellAddress{1U, 1U}));
}

// ---------------------------------------------------------------------------
// Text rules evaluate through their stored formula; the text attribute is
// only the dialog operand (Mac Excel 365: cells "x", "y", "xy", #DIV/0!).
// ---------------------------------------------------------------------------

namespace {

/// The cells of A1:A4 a text rule with `text` and `formula` formats.
std::string TextRuleMatches(RuleType type, std::optional<std::string> text, std::optional<std::string> formula) {
  CFEvalHarness harness;
  const Value cells[4] = {Value::text("x"), Value::text("y"), Value::text("xy"), Value::error(ErrorCode::Div0)};
  for (std::uint32_t row = 0; row < 4U; ++row) {
    harness.sheet.set_cell_value(row, 0, cells[row]);
  }
  CFRule rule = MakeRule(type);
  rule.text = std::move(text);
  rule.formula1 = std::move(formula);
  std::string hits;
  for (std::uint32_t row = 0; row < 4U; ++row) {
    if (match_rule(rule, cells[row], harness.context(At(0, 0), At(row, 0)))) {
      hits += "A" + std::to_string(row + 1U) + " ";
    }
  }
  return hits;
}

}  // namespace

TEST(CFEvaluator, ContainsTextFollowsItsFormulaNotItsText) {
  const std::string f = "NOT(ISERROR(SEARCH(\"y\",A1)))";
  EXPECT_EQ(TextRuleMatches(RuleType::ContainsText, "x", f), "A2 A3 ");
  EXPECT_EQ(TextRuleMatches(RuleType::ContainsText, std::nullopt, f), "A2 A3 ");
  EXPECT_EQ(TextRuleMatches(RuleType::ContainsText, "", f), "A2 A3 ");
}

TEST(CFEvaluator, NotContainsTextFollowsItsFormulaNotItsText) {
  EXPECT_EQ(TextRuleMatches(RuleType::NotContainsText, "x", "ISERROR(SEARCH(\"y\",A1))"), "A1 A4 ");
}

TEST(CFEvaluator, BeginsWithFollowsItsFormulaNotItsText) {
  EXPECT_EQ(TextRuleMatches(RuleType::BeginsWith, "x", "LEFT(A1,LEN(\"y\"))=\"y\""), "A2 ");
}

TEST(CFEvaluator, EndsWithFollowsItsFormulaNotItsText) {
  EXPECT_EQ(TextRuleMatches(RuleType::EndsWith, "x", "RIGHT(A1,LEN(\"y\"))=\"y\""), "A2 A3 ");
}

TEST(CFEvaluator, AgreeingTextRulesMatchTheMeasuredCells) {
  EXPECT_EQ(TextRuleMatches(RuleType::ContainsText, "x", "NOT(ISERROR(SEARCH(\"x\",A1)))"), "A1 A3 ");
  EXPECT_EQ(TextRuleMatches(RuleType::NotContainsText, "x", "ISERROR(SEARCH(\"x\",A1))"), "A2 A4 ");
  EXPECT_EQ(TextRuleMatches(RuleType::BeginsWith, "x", "LEFT(A1,LEN(\"x\"))=\"x\""), "A1 A3 ");
  EXPECT_EQ(TextRuleMatches(RuleType::EndsWith, "x", "RIGHT(A1,LEN(\"x\"))=\"x\""), "A1 ");
}

// Mac Excel 365: a containsText rule with text="a" and no formula, read from a file, formats no cell.
TEST(CFEvaluator, TextRuleWithoutFormulaMatchesNothing) {
  for (const RuleType type :
       {RuleType::ContainsText, RuleType::NotContainsText, RuleType::BeginsWith, RuleType::EndsWith}) {
    EXPECT_EQ(TextRuleMatches(type, "x", std::nullopt), "");
  }
}

// The rule `formula` on Sheet1!C1, judged through `evaluate_cf_at` and `evaluate_cf_for_range`: "at=<0|1>
// range=<0|1>", 1 when the rule fires.
std::string RuleVerdicts(Workbook& wb, const std::string& formula) {
  Sheet& sheet = wb.sheet(0);
  sheet.mutable_conditional_formats().clear();
  ConditionalFormat block;
  block.sqref.push_back(MakeRange(0U, 2U, 0U, 2U));
  CFRule rule = MakeRule(RuleType::Expression);
  rule.formula1 = formula;
  block.rules.push_back(std::move(rule));
  sheet.mutable_conditional_formats().push_back(std::move(block));
  Arena arena;
  eval::EvalState state;
  state.hold_cycle_members();
  const eval::EvalContext eval_ctx(wb, sheet, state);
  CFHost host;
  host.arena = &arena;
  host.registry = &eval::default_registry();
  host.eval_ctx = &eval_ctx;
  const bool at = !evaluate_cf_at(sheet, At(0U, 2U), host).empty();
  const auto range = evaluate_cf_for_range(sheet, MakeRange(0U, 2U, 0U, 2U), host);
  EXPECT_TRUE(range.has_value());
  const bool in_range = range.has_value() && !range.value().empty();
  return std::string("at=") + (at ? "1" : "0") + " range=" + (in_range ? "1" : "0");
}

void Recalc(Workbook& wb) {
  ASSERT_TRUE(wb.recalc(eval::default_registry()).has_value());
  ASSERT_FALSE(wb.has_dirty_cells());
}

// On a calculated workbook a rule reads a volatile cell's stored value, the one the sheet shows, every time.
TEST(CFEvaluator, RuleReadsAVolatileCellsStoredValueOnACalculatedBook) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(wb.set_cell_formula(0U, 0U, 0U, "=RAND()").has_value());
  Recalc(wb);
  wb.sheet(0).set_cell_cached_value(0U, 0U, Value::number(0.25));
  EXPECT_EQ(RuleVerdicts(wb, "$A$1=0.25"), "at=1 range=1");
  EXPECT_EQ(RuleVerdicts(wb, "$A$1=0.25"), "at=1 range=1");
}

// A rule reads a formula cell that has never been calculated as it is stored, blank, and the calculated value once
// the workbook is calculated.
TEST(CFEvaluator, RuleReadsAPendingCellAsStoredUntilCalculated) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(wb.set_cell_formula(0U, 0U, 0U, "=2+3").has_value());
  ASSERT_TRUE(wb.has_dirty_cells());
  EXPECT_EQ(RuleVerdicts(wb, "$A$1=5"), "at=0 range=0");
  EXPECT_EQ(RuleVerdicts(wb, "ISBLANK($A$1)"), "at=1 range=1");
  Recalc(wb);
  EXPECT_EQ(RuleVerdicts(wb, "$A$1=5"), "at=1 range=1");
}

// Under manual calculation a rule reads a formula cell whose precedent changed at its stale stored value, as the
// sheet shows it, while the changed constant reads as entered.
TEST(CFEvaluator, RuleReadsAStaleCellUnderManualCalculation) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(wb.set_cell_value(0U, 0U, 0U, Value::number(1.0)).has_value());
  ASSERT_TRUE(wb.set_cell_formula(0U, 0U, 1U, "=A1*2").has_value());
  Recalc(wb);
  wb.set_calc_mode(CalcMode::kManual);
  ASSERT_TRUE(wb.set_cell_value(0U, 0U, 0U, Value::number(10.0)).has_value());
  ASSERT_TRUE(wb.has_dirty_cells());
  EXPECT_EQ(RuleVerdicts(wb, "$B$1>5"), "at=0 range=0");
  EXPECT_EQ(RuleVerdicts(wb, "$B$1=2"), "at=1 range=1");
  EXPECT_EQ(RuleVerdicts(wb, "$A$1=10"), "at=1 range=1");
}

// A rule reads an iterative cycle's member at its iterated value, a spill's anchor and member cells, and a cell of
// another sheet as calculated.
TEST(CFEvaluator, RuleReadsCycleSpillAndOtherSheetCellsAsCalculated) {
  Workbook wb = Workbook::create();
  IterativeOptions options;
  options.enabled = true;
  options.max_iterations = 3U;
  wb.set_iterative_options(options);
  ASSERT_TRUE(wb.set_cell_formula(0U, 0U, 0U, "=A1+1").has_value());
  ASSERT_TRUE(wb.set_cell_formula(0U, 0U, 3U, "=SEQUENCE(3)").has_value());
  const std::size_t other = wb.add_sheet("Sheet2");
  ASSERT_TRUE(wb.set_cell_formula(other, 0U, 0U, "=2*3").has_value());
  Recalc(wb);
  const Value iterated = wb.sheet(0).resolve_cell_value(0U, 0U);
  ASSERT_TRUE(iterated.is_number());
  ASSERT_GT(iterated.as_number(), 0.0);
  EXPECT_EQ(RuleVerdicts(wb, "$A$1=" + std::to_string(static_cast<int>(iterated.as_number()))), "at=1 range=1");
  EXPECT_EQ(RuleVerdicts(wb, "AND($D$1=1,$D$3=3)"), "at=1 range=1");
  EXPECT_EQ(RuleVerdicts(wb, "SUM($D$1#)=6"), "at=1 range=1");
  EXPECT_EQ(RuleVerdicts(wb, "Sheet2!$A$1=6"), "at=1 range=1");
}

}  // namespace
}  // namespace formulon::cf
