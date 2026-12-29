//
// End-to-end tests for XIRR and XNPV. Both ride the lazy dispatch seam in
// `src/eval/financial_lazy.cpp` because each needs the un-flattened AST
// of two parallel range arguments (`values` alongside `dates`) plus, for
// XIRR, a trailing scalar `guess`. The harness here mirrors the pattern
// used by the MIRR range tests in `builtins_financial2_test.cpp`: a
// workbook is populated with literal cells and the formula is evaluated
// through the default registry + bound EvalContext.

#include <cmath>
#include <iomanip>
#include <sstream>
#include <string>
#include <string_view>
#include <utility>

#include "eval/eval_context.h"
#include "eval/eval_state.h"
#include "eval/function_registry.h"
#include "eval/tree_walker.h"
#include "gtest/gtest.h"
#include "parser/ast.h"
#include "parser/parser.h"
#include "sheet.h"
#include "util/test_eval_helpers.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

using formulon::test::EvalSource;
using formulon::test::EvalSourceIn;

// Builds the Microsoft XIRR / XNPV documentation fixture:
//   values = {-10000, 2750, 4250, 3250, 2750}
//   dates  = {1/1/2008, 3/1/2008, 10/30/2008, 2/15/2009, 4/1/2009}
// Excel 1900 serials for those dates (verified against Mac Excel):
//   39448, 39508, 39751, 39859, 39904
// Column A holds values, column B holds date serials.
Workbook MakeMicrosoftFixture() {
  Workbook wb = Workbook::create();
  auto& s = wb.sheet(0);
  s.set_cell_value(0, 0, Value::number(-10000.0));
  s.set_cell_value(1, 0, Value::number(2750.0));
  s.set_cell_value(2, 0, Value::number(4250.0));
  s.set_cell_value(3, 0, Value::number(3250.0));
  s.set_cell_value(4, 0, Value::number(2750.0));
  s.set_cell_value(0, 1, Value::number(39448.0));
  s.set_cell_value(1, 1, Value::number(39508.0));
  s.set_cell_value(2, 1, Value::number(39751.0));
  s.set_cell_value(3, 1, Value::number(39859.0));
  s.set_cell_value(4, 1, Value::number(39904.0));
  return wb;
}

// ---------------------------------------------------------------------------
// XNPV
// ---------------------------------------------------------------------------

TEST(FinancialXnpv, MicrosoftReference) {
  // Microsoft docs: XNPV(0.09, values, dates) ~= 2086.647602.
  Workbook wb = MakeMicrosoftFixture();
  const Value v = EvalSourceIn("=XNPV(0.09, A1:A5, B1:B5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number()) << "kind=" << static_cast<int>(v.kind());
  EXPECT_NEAR(v.as_number(), 2086.647602, 1e-6);
}

TEST(FinancialXnpv, ZeroRateIsNum) {
  // Mathematically rate = 0 collapses every term to v[i] and yields the
  // undiscounted schedule total, but Mac Excel 365 (16.108.1, ja-JP)
  // treats rate == 0 as an input error and surfaces #NUM! before any
  // math runs. 1-bit parity requires the same behaviour.
  Workbook wb = MakeMicrosoftFixture();
  const Value v = EvalSourceIn("=XNPV(0, A1:A5, B1:B5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(FinancialXnpv, RateMinusOneIsNum) {
  // rate = -1 drives (1+rate) to zero; division would blow up. Excel
  // rejects this with #NUM! before any math runs.
  Workbook wb = MakeMicrosoftFixture();
  const Value v = EvalSourceIn("=XNPV(-1, A1:A5, B1:B5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(FinancialXnpv, RateBelowMinusOneIsNum) {
  Workbook wb = MakeMicrosoftFixture();
  const Value v = EvalSourceIn("=XNPV(-1.5, A1:A5, B1:B5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(FinancialXnpv, MismatchedRangeSizesIsNum) {
  Workbook wb = MakeMicrosoftFixture();
  // 5 values vs 4 dates -> #NUM!.
  const Value v = EvalSourceIn("=XNPV(0.1, A1:A5, B1:B4)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

// Mac Excel 365: a lone error value (a scalar or a one-cell reference)
// answers before the count check, a count mismatch beats any array's error
// element, then the earliest error position answers, the date's error first
// for XIRR and the value's first for XNPV.
TEST(FinancialXnpvXirr, ErrorAndCountOrder) {
  Workbook wb = Workbook::create();
  auto& s = wb.sheet(0);
  s.set_cell_value(0, 1, Value::number(-100.0));
  s.set_cell_value(1, 1, Value::error(ErrorCode::NA));
  s.set_cell_value(0, 2, Value::number(45000.0));
  s.set_cell_value(2, 1, Value::error(ErrorCode::NA));
  const std::pair<const char*, ErrorCode> cases[] = {
      {"=XNPV(0.1,{-100;60},{#N/A})", ErrorCode::Num},
      {"=XIRR({-100;60},{#N/A})", ErrorCode::Num},
      {"=XNPV(0.1,{-100;#N/A},45000)", ErrorCode::Num},
      {"=XNPV(0.1,B1:B2,C1)", ErrorCode::Num},
      {"=XNPV(0.1,CHOOSE({1;2},-100,NA()),45000)", ErrorCode::Num},
      {"=XNPV(0.1,{-100;60},CHOOSE({1},NA()))", ErrorCode::Num},
      {"=XIRR(B1:B2,{45000;45100;45200})", ErrorCode::Num},
      {"=XNPV(0.1,{-100;60},1/0)", ErrorCode::Div0},
      {"=XNPV(0.2036,B3,{44205;45070;46123;46186})", ErrorCode::NA},
      {"=XIRR({-100,#DIV/0!,60},{45000,45050,#N/A})", ErrorCode::Div0},
      {"=XNPV(0.1,{-100,#DIV/0!,60},{45000,45050,#N/A})", ErrorCode::Div0},
      {"=XIRR({-100,#DIV/0!,60},{45000,45050,#VALUE!})", ErrorCode::Div0},
      {"=XNPV(0.1,{-100,60,#VALUE!},{45000,#DIV/0!,45100})", ErrorCode::Div0},
      {"=XIRR({-100,#N/A,60},{45000,#DIV/0!,45100})", ErrorCode::Div0},
      {"=XIRR({-100,#DIV/0!,60},{45000,#N/A,45100})", ErrorCode::NA},
      {"=XNPV(0.1,{-100,#N/A,60},{45000,#DIV/0!,45100})", ErrorCode::NA},
      {"=XNPV(0.1,{-100,#DIV/0!,60},{45000,#N/A,45100})", ErrorCode::Div0},
      {"=XNPV(0.1,B1:B2,{45000;#DIV/0!})", ErrorCode::NA},
  };
  for (const auto& [src, want] : cases) {
    const Value v = EvalSourceIn(src, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_error()) << src;
    EXPECT_EQ(v.as_error(), want) << src;
  }
}

TEST(FinancialXnpv, ArgumentErrorPropagates) {
  Workbook wb = MakeMicrosoftFixture();
  // The rate arg is `1/0` which is #DIV/0!; that error must win.
  const Value v = EvalSourceIn("=XNPV(1/0, A1:A5, B1:B5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

// ---------------------------------------------------------------------------
// XIRR
// ---------------------------------------------------------------------------

TEST(FinancialXirr, MicrosoftReference) {
  // Microsoft docs: XIRR(values, dates, 0.1) ~= 0.373362535.
  Workbook wb = MakeMicrosoftFixture();
  const Value v = EvalSourceIn("=XIRR(A1:A5, B1:B5, 0.1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number()) << "kind=" << static_cast<int>(v.kind());
  EXPECT_NEAR(v.as_number(), 0.373362535, 1e-6);
}

TEST(FinancialXirr, DefaultGuessMatchesExplicitTenPercent) {
  // Arity-2 XIRR must produce the same rate as arity-3 with guess=0.1.
  Workbook wb = MakeMicrosoftFixture();
  const Value implicit = EvalSourceIn("=XIRR(A1:A5, B1:B5)", wb, wb.sheet(0));
  const Value explicit_guess = EvalSourceIn("=XIRR(A1:A5, B1:B5, 0.1)", wb, wb.sheet(0));
  ASSERT_TRUE(implicit.is_number());
  ASSERT_TRUE(explicit_guess.is_number());
  EXPECT_NEAR(implicit.as_number(), explicit_guess.as_number(), 1e-9);
}

TEST(FinancialXirr, XirrResidualStaysWithinExcelStopRule) {
  // Excel stops bisecting once XNPV at the rate falls below 2e-8 of the
  // largest cash flow, so the residual is small but not Newton-tight.
  Workbook wb = MakeMicrosoftFixture();
  const Value r = EvalSourceIn("=XIRR(A1:A5, B1:B5)", wb, wb.sheet(0));
  ASSERT_TRUE(r.is_number());
  std::ostringstream oss;
  oss << std::setprecision(17) << r.as_number();
  const std::string formula = "=XNPV(" + oss.str() + ", A1:A5, B1:B5)";
  const Value residual = EvalSourceIn(formula, wb, wb.sheet(0));
  ASSERT_TRUE(residual.is_number());
  EXPECT_LT(std::fabs(residual.as_number()), 2e-8 * 10000.0);
}

TEST(FinancialXirr, AllPositiveIsNum) {
  Workbook wb = Workbook::create();
  auto& s = wb.sheet(0);
  s.set_cell_value(0, 0, Value::number(100.0));
  s.set_cell_value(1, 0, Value::number(200.0));
  s.set_cell_value(0, 1, Value::number(39448.0));
  s.set_cell_value(1, 1, Value::number(39508.0));
  const Value v = EvalSourceIn("=XIRR(A1:A2, B1:B2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(FinancialXirr, AllNegativeIsNum) {
  Workbook wb = Workbook::create();
  auto& s = wb.sheet(0);
  s.set_cell_value(0, 0, Value::number(-100.0));
  s.set_cell_value(1, 0, Value::number(-200.0));
  s.set_cell_value(0, 1, Value::number(39448.0));
  s.set_cell_value(1, 1, Value::number(39508.0));
  const Value v = EvalSourceIn("=XIRR(A1:A2, B1:B2)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(FinancialXirr, SingleCashFlowIsNotAvailable) {
  // Fewer than two surviving cash flows leave no rate to find: #N/A.
  Workbook wb = Workbook::create();
  auto& s = wb.sheet(0);
  s.set_cell_value(0, 0, Value::number(-100.0));
  s.set_cell_value(0, 1, Value::number(39448.0));
  const Value v = EvalSourceIn("=XIRR(A1:A1, B1:B1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

TEST(FinancialXirr, MismatchedRangeSizesIsNum) {
  Workbook wb = MakeMicrosoftFixture();
  const Value v = EvalSourceIn("=XIRR(A1:A5, B1:B4)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(FinancialXirr, GuessAtMinusOneIsNum) {
  Workbook wb = MakeMicrosoftFixture();
  const Value v = EvalSourceIn("=XIRR(A1:A5, B1:B5, -1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(FinancialXirr, GuessBelowMinusOneIsNum) {
  Workbook wb = MakeMicrosoftFixture();
  const Value v = EvalSourceIn("=XIRR(A1:A5, B1:B5, -1.5)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(FinancialXirr, LoneValueAgainstTwoDatesIsNum) {
  // A lone value is a one-flow series, so two dates do not pair with it.
  const Value v = EvalSource("=XIRR(1+2, {1,2})");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(FinancialXirr, ArgumentErrorPropagates) {
  Workbook wb = MakeMicrosoftFixture();
  // guess = 1/0 -> #DIV/0! wins before the iteration starts.
  const Value v = EvalSourceIn("=XIRR(A1:A5, B1:B5, 1/0)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(FinancialXirr, ArrayLiteralArgsWork) {
  // The lazy dispatcher must also handle inline ArrayLiteral ranges,
  // matching the IRR / MIRR path.
  const Value v = EvalSource("=XIRR({-10000, 2750, 4250, 3250, 2750}, {39448, 39508, 39751, 39859, 39904}, 0.1)");
  ASSERT_TRUE(v.is_number()) << "kind=" << static_cast<int>(v.kind());
  EXPECT_NEAR(v.as_number(), 0.373362535, 1e-6);
}

TEST(FinancialXirr, ArityTooFew) {
  const Value v = EvalSource("=XIRR({-1,1})");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(FinancialXnpv, ArityTooFew) {
  const Value v = EvalSource("=XNPV(0.1, {-1,1})");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(FinancialXnpv, ArityTooMany) {
  const Value v = EvalSource("=XNPV(0.1, {-1,1}, {1,2}, 3)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

// XNPV follows the Analysis-ToolPak rule on its scalar rate.
TEST(BuiltinsXnpvAnalysisToolPak, BoolRateIsValue) {
  const Value v = EvalSource("=XNPV(TRUE,{1,2},{1,2})");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsXnpvAnalysisToolPak, OmittedRateIsNA) {
  const Value v = EvalSource("=XNPV(,{-1,2},{1,2})");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

TEST(BuiltinsXirrAnalysisToolPak, BoolGuessIsValue) {
  const Value v = EvalSource("=XIRR({-100,110},{1,400},TRUE)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsXirrAnalysisToolPak, OmittedGuessMatchesAbsentGuess) {
  const Value omitted = EvalSource("=XIRR({-100,110},{1,400},)");
  const Value absent = EvalSource("=XIRR({-100,110},{1,400})");
  ASSERT_TRUE(omitted.is_number());
  ASSERT_TRUE(absent.is_number());
  EXPECT_EQ(omitted.as_number(), absent.as_number());
}

TEST(BuiltinsXnpvXirr, DatePastTheLastSerialIsNum) {
  for (const char* src : {"=XNPV(0.1,{-100,110},{45000,2958466})", "=XIRR({-100,110},{45000,3000000})"}) {
    const Value v = EvalSource(src);
    ASSERT_TRUE(v.is_error()) << src;
    EXPECT_EQ(v.as_error(), ErrorCode::Num) << src;
  }
  EXPECT_TRUE(EvalSource("=XNPV(0.1,{-100,110},{2958000,2958465})").is_number());
}

TEST(BuiltinsXnpvXirr, ABlankDateBesideAValueIsDateZero) {
  Workbook wb = Workbook::create();
  Sheet& s = wb.sheet(0);
  s.set_cell_value(0U, 0U, Value::number(-100.0));
  s.set_cell_value(1U, 0U, Value::number(60.0));
  s.set_cell_value(2U, 0U, Value::number(60.0));
  s.set_cell_value(0U, 1U, Value::number(45000.0));
  s.set_cell_value(2U, 1U, Value::number(45300.0));
  for (const char* src : {"=XNPV(0.1,A1:A3,B1:B3)", "=XIRR(A1:A3,B1:B3)"}) {
    const Value v = EvalSourceIn(src, wb, s);
    ASSERT_TRUE(v.is_error()) << src << " " << v.debug_to_string();
    EXPECT_EQ(v.as_error(), ErrorCode::Num) << src;
  }
  s.set_cell_value(0U, 1U, Value::blank());
  s.set_cell_value(1U, 1U, Value::number(45100.0));
  const Value xnpv = EvalSourceIn("=XNPV(0.1,A1:A3,B1:B3)", wb, s);
  ASSERT_TRUE(xnpv.is_error());
  EXPECT_EQ(xnpv.as_error(), ErrorCode::Value);
  const Value xirr = EvalSourceIn("=XIRR(A1:A3,B1:B3)", wb, s);
  ASSERT_TRUE(xirr.is_number()) << xirr.debug_to_string();
  EXPECT_EQ(xirr.as_number(), 0.0014733701944351196);
}

TEST(BuiltinsXnpvXirr, AScheduleWithoutADateIsAnError) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0U, 0U, Value::number(-100.0));
  wb.sheet(0).set_cell_value(1U, 0U, Value::number(110.0));
  const Value xnpv = test::EvalSourceIn("=XNPV(0.1,A1:A2,B1:B2)", wb, wb.sheet(0));
  ASSERT_TRUE(xnpv.is_error());
  EXPECT_EQ(xnpv.as_error(), ErrorCode::Value);
  const Value xirr = test::EvalSourceIn("=XIRR(A1:A2,B1:B2)", wb, wb.sheet(0));
  ASSERT_TRUE(xirr.is_error());
  EXPECT_EQ(xirr.as_error(), ErrorCode::Num);
}

}  // namespace
}  // namespace eval
}  // namespace formulon
