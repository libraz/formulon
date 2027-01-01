// An Analysis-ToolPak function reads each single-value argument as a value: a reference of more than one cell
// gives a plain #VALUE! rather than lifting the call over its cells, while an array lifts per element. A plain
// scalar function keeps lifting over a multi-cell reference.
// Excel behaviour: tests/oracle/cases/atp_reference_args.yaml.

#include <cstddef>
#include <cstdint>
#include <set>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "eval/eval_context.h"
#include "eval/eval_state.h"
#include "eval/function_registry.h"
#include "eval/host_call.h"
#include "eval/host_functions.h"
#include "eval/tree_walker.h"
#include "eval/tree_walker_lazy_table.h"
#include "gtest/gtest.h"
#include "parser/ast.h"
#include "parser/parser.h"
#include "sheet.h"
#include "test_eval_helpers.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

Value EvalIn(std::string_view src, const Workbook& wb) {
  static thread_local Arena parse_arena;
  static thread_local Arena eval_arena;
  parse_arena.reset();
  eval_arena.reset();
  parser::Parser p(src, parse_arena);
  parser::AstNode* root = p.parse();
  EXPECT_NE(root, nullptr) << "parse failed for: " << src;
  if (root == nullptr) {
    return Value::error(ErrorCode::Name);
  }
  EvalState state;
  const EvalContext ctx = test::workbook_context(wb, wb.sheet(0), state);
  return evaluate(*root, eval_arena, default_registry(), ctx);
}

// A1 = 7, A2 = 3, B1 = "101", B2 = "11".
Workbook SeededBook() {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(7.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(3.0));
  wb.sheet(0).set_cell_value(0, 1, Value::text("101"));
  wb.sheet(0).set_cell_value(1, 1, Value::text("11"));
  return wb;
}

void ExpectNumbers(const Value& v, std::uint32_t rows, std::uint32_t cols, const std::vector<double>& expected) {
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), rows);
  ASSERT_EQ(v.as_array_cols(), cols);
  const Value* cells = v.as_array_cells();
  for (std::size_t i = 0; i < expected.size(); ++i) {
    ASSERT_TRUE(cells[i].is_number()) << "cell " << i;
    EXPECT_EQ(cells[i].as_number(), expected[i]) << "cell " << i;
  }
}

void ExpectPlainValueError(std::string_view src, const Workbook& wb) {
  const Value v = EvalIn(src, wb);
  ASSERT_TRUE(v.is_error()) << src;
  EXPECT_EQ(v.as_error(), ErrorCode::Value) << src;
}

TEST(AtpReferenceArgs, ScalarFunctionLiftsOverAMultiCellReference) {
  const Workbook wb = SeededBook();
  ExpectNumbers(EvalIn("=ABS(A1:A2)", wb), 2U, 1U, {7.0, 3.0});
  ExpectNumbers(EvalIn("=LEN(B1:B2)", wb), 2U, 1U, {3.0, 2.0});
}

TEST(AtpReferenceArgs, AnalysisToolPakFunctionRefusesAMultiCellReference) {
  const Workbook wb = SeededBook();
  ExpectPlainValueError("=QUOTIENT(A1:A2,2)", wb);
  ExpectPlainValueError("=QUOTIENT(7,A1:A2)", wb);
  ExpectPlainValueError("=BIN2DEC(B1:B2)", wb);
  ExpectPlainValueError("=ERF.PRECISE(A1:A2)", wb);
  ExpectPlainValueError("=FVSCHEDULE(A1:A2,0.1)", wb);
  ExpectPlainValueError("=QUOTIENT(A:A,2)", wb);
  ExpectPlainValueError("=LET(r,A1:A2,QUOTIENT(r,2))", wb);
}

TEST(AtpReferenceArgs, AnalysisToolPakFunctionLiftsOverAnArray) {
  const Workbook wb = SeededBook();
  ExpectNumbers(EvalIn("=QUOTIENT({7;3},2)", wb), 2U, 1U, {3.0, 1.0});
  ExpectNumbers(EvalIn("=QUOTIENT(A1:A2+0,2)", wb), 2U, 1U, {3.0, 1.0});
  ExpectNumbers(EvalIn("=QUOTIENT(--A1:A2,2)", wb), 2U, 1U, {3.0, 1.0});
  ExpectNumbers(EvalIn("=BIN2DEC(B1:B2&\"\")", wb), 2U, 1U, {5.0, 3.0});
}

ErrorCode CellError(const Value& v, std::size_t index) {
  const Value cell = v.is_array() ? v.as_array_cells()[index] : v;
  return cell.is_error() ? cell.as_error() : ErrorCode::Null;
}

TEST(AtpReferenceArgs, ABooleanElementIsAValueError) {
  const Workbook wb = SeededBook();
  for (const std::string_view src : {"=FACTDOUBLE({TRUE})",
                                     "=SQRTPI({TRUE})",
                                     "=ISODD({TRUE})",
                                     "=DELTA({TRUE})",
                                     "=ERF({TRUE})",
                                     "=BIN2DEC({TRUE})",
                                     "=DEC2BIN({TRUE})",
                                     "=IMABS({TRUE})",
                                     "=BESSELJ({TRUE},1)",
                                     "=BESSELJ(1,{TRUE})",
                                     "=MROUND({TRUE},1)",
                                     "=MROUND(1,{TRUE})",
                                     "=CONVERT({TRUE},\"m\",\"cm\")",
                                     "=DOLLARDE(1,{TRUE})",
                                     "=EFFECT({TRUE},2)",
                                     "=NOMINAL(1,{TRUE})",
                                     "=COMPLEX({TRUE},1)",
                                     "=COMPLEX(1,{TRUE})",
                                     "=IMPOWER(\"1+i\",{TRUE})",
                                     "=RANDBETWEEN({TRUE},1)",
                                     "=RANDBETWEEN(1,{TRUE})",
                                     "=EDATE({TRUE},1)",
                                     "=EDATE(40000,{TRUE})",
                                     "=EOMONTH({TRUE},1)",
                                     "=EOMONTH(40000,{TRUE})",
                                     "=YEARFRAC({TRUE},400)",
                                     "=YEARFRAC(1,400,{TRUE})",
                                     "=WEEKNUM({TRUE})",
                                     "=WEEKNUM(40000,{TRUE})",
                                     "=WORKDAY({TRUE},1)",
                                     "=WORKDAY(40000,{TRUE})",
                                     "=NETWORKDAYS({TRUE},9)",
                                     "=SERIESSUM({TRUE},1,1,1)",
                                     "=CUMIPMT(0.1,12,1000,{TRUE},2,0)",
                                     "=COUPNUM(40000,41000,{TRUE})",
                                     "=DISC(40000,41000,97,100,{TRUE})",
                                     "=PRICE(40000,41000,0.05,0.06,100,2,{TRUE})",
                                     "=TBILLEQ(40000,40100,{TRUE})",
                                     "=ACCRINTM(40000,41000,0.1,1000,{TRUE})",
                                     "=DURATION(40000,41000,0.05,0.06,2,{TRUE})"}) {
    EXPECT_EQ(CellError(EvalIn(src, wb), 0U), ErrorCode::Value) << src;
  }
}

TEST(AtpReferenceArgs, TheElementsBesideABooleanOneCalculate) {
  const Workbook wb = SeededBook();
  const Value v = EvalIn("=FACTDOUBLE({TRUE,2})", wb);
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(CellError(v, 0U), ErrorCode::Value);
  ASSERT_TRUE(v.as_array_cells()[1].is_number());
  EXPECT_EQ(v.as_array_cells()[1].as_number(), 2.0);
}

TEST(AtpReferenceArgs, TheLeftMostBadElementIsReported) {
  const Workbook wb = SeededBook();
  EXPECT_EQ(CellError(EvalIn("=QUOTIENT({#DIV/0!},{TRUE})", wb), 0U), ErrorCode::Div0);
  EXPECT_EQ(CellError(EvalIn("=QUOTIENT({TRUE},{#DIV/0!})", wb), 0U), ErrorCode::Value);
  EXPECT_EQ(CellError(EvalIn("=MROUND({#DIV/0!},{TRUE})", wb), 0U), ErrorCode::Div0);
}

TEST(AtpReferenceArgs, AFunctionOutsideTheToolPakCountsABooleanElement) {
  const Workbook wb = SeededBook();
  ExpectNumbers(EvalIn("=ABS({TRUE})", wb), 1U, 1U, {1.0});
  ExpectNumbers(EvalIn("=FACT({TRUE})", wb), 1U, 1U, {1.0});
}

TEST(AtpReferenceArgs, AnalysisToolPakFunctionReadsAOneCellReferenceAsAValue) {
  const Workbook wb = SeededBook();
  const Value one = EvalIn("=QUOTIENT(A1:A1,2)", wb);
  ASSERT_TRUE(one.is_number());
  EXPECT_EQ(one.as_number(), 3.0);
  const Value named = EvalIn("=LET(r,A2,QUOTIENT(r,2))", wb);
  ASSERT_TRUE(named.is_number());
  EXPECT_EQ(named.as_number(), 1.0);
}

TEST(AtpReferenceArgs, RangeReadingAnalysisToolPakFunctionsAggregate) {
  const Workbook wb = SeededBook();
  const Value gcd = EvalIn("=GCD(A1:A2)", wb);
  ASSERT_TRUE(gcd.is_number());
  EXPECT_EQ(gcd.as_number(), 1.0);
}

// Every eager Analysis-ToolPak function whose arguments are all single values; the rest read ranges.
TEST(AtpReferenceArgs, EagerAnalysisToolPakSetIsListed) {
  const std::set<std::string> single_value = {
      "BESSELI",  "BESSELJ",  "BESSELK",     "BESSELY",     "BIN2DEC",   "BIN2HEX",      "BIN2OCT",     "COMPLEX",
      "CONVERT",  "CUMIPMT",  "CUMPRINC",    "DEC2BIN",     "DEC2HEX",   "DEC2OCT",      "DELTA",       "DOLLARDE",
      "DOLLARFR", "EFFECT",   "ERF",         "ERF.PRECISE", "ERFC",      "ERFC.PRECISE", "FACTDOUBLE",  "GESTEP",
      "HEX2BIN",  "HEX2DEC",  "HEX2OCT",     "IMABS",       "IMAGINARY", "IMARGUMENT",   "IMCONJUGATE", "IMCOS",
      "IMCOSH",   "IMCOT",    "IMCSC",       "IMCSCH",      "IMDIV",     "IMEXP",        "IMLN",        "IMLOG10",
      "IMLOG2",   "IMPOWER",  "IMREAL",      "IMSEC",       "IMSECH",    "IMSIN",        "IMSINH",      "IMSQRT",
      "IMSUB",    "IMTAN",    "ISEVEN",      "ISODD",       "MROUND",    "NOMINAL",      "OCT2BIN",     "OCT2DEC",
      "OCT2HEX",  "QUOTIENT", "RANDBETWEEN", "SQRTPI"};
  // FVSCHEDULE reads its schedule as a range and its principal as a single value.
  const std::set<std::string> range_reading = {"FVSCHEDULE", "GCD", "IMPRODUCT", "IMSUM", "LCM", "MULTINOMIAL"};
  struct Sets {
    std::set<std::string> single;
    std::set<std::string> ranges;
  } got;
  default_registry().for_each_name(
      [](std::string_view name, void* out) {
        const FunctionDef* def = default_registry().lookup(name);
        if (def == nullptr || def->atp_params == ParamSet::kNone) {
          return;
        }
        auto* sets = static_cast<Sets*>(out);
        (def->accepts_ranges ? sets->ranges : sets->single).emplace(name);
      },
      &got);
  EXPECT_EQ(got.single, single_value);
  EXPECT_EQ(got.ranges, range_reading);
}

// A1 = 40000, B1 = 40100, A2 = 40200, B2 = 40300, C1 = 7, C2 = 3.
Workbook DateBook() {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(40000.0));
  wb.sheet(0).set_cell_value(0, 1, Value::number(40100.0));
  wb.sheet(0).set_cell_value(1, 0, Value::number(40200.0));
  wb.sheet(0).set_cell_value(1, 1, Value::number(40300.0));
  wb.sheet(0).set_cell_value(0, 2, Value::number(7.0));
  wb.sheet(0).set_cell_value(1, 2, Value::number(3.0));
  return wb;
}

// `v` is a rows x cols array whose first element is a plain #VALUE! and whose later elements are `rest`.
void ExpectPaired(const Value& v, std::uint32_t rows, std::uint32_t cols, const std::vector<double>& rest) {
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), rows);
  ASSERT_EQ(v.as_array_cols(), cols);
  const Value* cells = v.as_array_cells();
  ASSERT_TRUE(cells[0].is_error());
  EXPECT_EQ(cells[0].as_error(), ErrorCode::Value);
  ASSERT_EQ(rest.size() + 1U, static_cast<std::size_t>(rows) * cols);
  for (std::size_t i = 0; i < rest.size(); ++i) {
    ASSERT_TRUE(cells[i + 1U].is_number()) << "cell " << i + 1U;
    EXPECT_EQ(cells[i + 1U].as_number(), rest[i]) << "cell " << i + 1U;
  }
}

// The second element reads the reference's first cell, every later one its last cell.
TEST(AtpReferenceArgs, PairedReferenceReadsFirstThenLastCell) {
  const Workbook wb = DateBook();
  ExpectPaired(EvalIn("=EDATE(A1:A2,{1;2;3;4})", wb), 4U, 1U, {40062.0, 40290.0, 40320.0});
  ExpectPaired(EvalIn("=EDATE(A1:B2,{1;2;3;4})", wb), 4U, 1U, {40062.0, 40392.0, 40423.0});
  ExpectPaired(EvalIn("=EDATE(A1:B2,{1,2;3,4})", wb), 2U, 2U, {40062.0, 40392.0, 40423.0});
  ExpectPaired(EvalIn("=EDATE(A1:B1,{1,2,3})", wb), 1U, 3U, {40062.0, 40192.0});
  ExpectPaired(EvalIn("=QUOTIENT(C1:C2,{2;4;8})", wb), 3U, 1U, {1.0, 0.0});
  ExpectPaired(EvalIn("=QUOTIENT({80;160;320},C1:C2)", wb), 3U, 1U, {22.0, 106.0});
  ExpectPaired(EvalIn("=WORKDAY(A1:B1,{1;2;3})", wb), 3U, 1U, {40002.0, 40105.0});
}

// A paired array of one element, or references with no array, keep the plain #VALUE! of the slot. Two references
// with no position left for an array (EDATE, QUOTIENT) never pair, so a function needs no exception for its number
// of paired parameters.
TEST(AtpReferenceArgs, PairingNeedsAnArrayOfTwoOrMore) {
  const Workbook wb = DateBook();
  const Value one = EvalIn("=EDATE(A1:A2,{7})", wb);
  ASSERT_TRUE(one.is_error() || (one.is_array() && one.as_array_cells()[0].is_error()));
  ExpectPlainValueError("=EDATE(A1:A2,A1:B1)", wb);
  ExpectPlainValueError("=QUOTIENT(A1:A2,C1:C2)", wb);
}

// A chained range pairs as its bounding box and a sheet-qualified range as written.
TEST(AtpReferenceArgs, ChainedAndSheetQualifiedRangesPair) {
  const Workbook wb = DateBook();
  ExpectPaired(EvalIn("=EDATE(A1:A2:A2,{1;2;3})", wb), 3U, 1U, {40062.0, 40290.0});
  ExpectPaired(EvalIn("=EDATE(A1:B1:A2,{1;2;3;4})", wb), 4U, 1U, {40062.0, 40392.0, 40423.0});
  ExpectPaired(EvalIn("=EDATE(Sheet1!A1:A2,{1;2;3})", wb), 3U, 1U, {40062.0, 40290.0});
}

// `v` is a column whose element `i` is #VALUE! where `want[i]` is null, else the value `want[i]` evaluates to.
void ExpectColumnOf(const Value& v, const Workbook& wb, const std::vector<const char*>& want) {
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), want.size());
  ASSERT_EQ(v.as_array_cols(), 1U);
  // Each EvalIn below releases the storage `v` lives in.
  const std::vector<Value> cells(v.as_array_cells(), v.as_array_cells() + want.size());
  for (std::size_t i = 0; i < want.size(); ++i) {
    const Value got = cells[i];
    if (want[i] == nullptr) {
      ASSERT_TRUE(got.is_error()) << i;
      EXPECT_EQ(got.as_error(), ErrorCode::Value) << i;
      continue;
    }
    const Value expected = EvalIn(want[i], wb);
    ASSERT_TRUE(got.is_number() && expected.is_number()) << i;
    EXPECT_EQ(got.as_number(), expected.as_number()) << i;
  }
}

// With two or more references, elements 1 and 2 are #VALUE! and every later one reads each reference's last cell;
// a one-cell reference is a value and does not count.
TEST(AtpReferenceArgs, SeveralReferencesReadTheirLastCells) {
  const Workbook wb = DateBook();
  ExpectColumnOf(EvalIn("=YEARFRAC(A1:A2,B1:B2,{0;1;2;3})", wb), wb,
                 {nullptr, nullptr, "=YEARFRAC(40200,40300,2)", "=YEARFRAC(40200,40300,3)"});
  ExpectColumnOf(EvalIn("=YEARFRAC(A1:A2,B1:B2,{0;1})", wb), wb, {nullptr, nullptr});
  ExpectColumnOf(EvalIn("=YEARFRAC(A1:A2,B1,{0;1;2})", wb), wb,
                 {nullptr, "=YEARFRAC(40000,40100,1)", "=YEARFRAC(40200,40100,2)"});
  ExpectColumnOf(EvalIn("=YEARFRAC(A1:B1,Sheet1!A2:B2,{0;1;2})", wb), wb,
                 {nullptr, nullptr, "=YEARFRAC(40100,40300,2)"});
}

// A computed array pairs like a literal, and a whole column or row pairs with its first cell, then its blank last one.
TEST(AtpReferenceArgs, ComputedArrayAndWholeAxisPair) {
  const Workbook wb = DateBook();
  ExpectPaired(EvalIn("=EDATE(A1:A2,{1;2;3;4}+0)", wb), 4U, 1U, {40062.0, 40290.0, 40320.0});
  ExpectPaired(EvalIn("=EDATE(A1:A2,SEQUENCE(4))", wb), 4U, 1U, {40062.0, 40290.0, 40320.0});
  ExpectPaired(EvalIn("=QUOTIENT(SEQUENCE(3,1,80,80),C1:C2)", wb), 3U, 1U, {22.0, 80.0});
  ExpectPaired(EvalIn("=EDATE(A:A,{1;2;3;4})", wb), 4U, 1U, {40062.0, 91.0, 121.0});
  ExpectPaired(EvalIn("=EDATE(1:1,{1;2;3;4})", wb), 4U, 1U, {40062.0, 91.0, 121.0});
  ExpectPaired(EvalIn("=QUOTIENT(C:C,{2;4;8})", wb), 3U, 1U, {1.0, 0.0});
  // A computed array where the callee does not lift (a holiday list) takes no part.
  ExpectPaired(EvalIn("=WORKDAY(A1:B1,{1;2;3},{7}+0)", wb), 3U, 1U, {40002.0, 40105.0});
}

// A call giving a reference is no array side, even where it gives a range: the call keeps the slot's plain #VALUE!.
// Capture: atp_reference_forms edate_index_side, edate_offset_side, edate_if_side, edate_choose_side.
TEST(AtpReferenceArgs, AReferenceGivingCallIsNoArraySide) {
  const Workbook wb = DateBook();
  for (const char* src : {"=EDATE(A1:A2,INDEX(C1:C2,0))", "=EDATE(A1:A2,OFFSET(C1,0,0,2,1))",
                          "=EDATE(A1:A2,IF(TRUE,C1:C2))", "=EDATE(A1:A2,CHOOSE(1,C1:C2))"}) {
    ExpectPlainValueError(src, wb);
  }
}

// MONTHS() returns {1;2;3;4} and counts its calls.
HostCallOutcome CountedMonths(HostCall& call, void* data) {
  ++*static_cast<int*>(data);
  const Value cells[4] = {Value::number(1.0), Value::number(2.0), Value::number(3.0), Value::number(4.0)};
  return call.set_result_array(4U, 1U, cells) ? HostCallOutcome::kOk : HostCallOutcome::kFailed;
}

// A computed argument is evaluated once, whether the call pairs or not.
TEST(AtpReferenceArgs, AComputedArgumentIsEvaluatedOnce) {
  struct Row {
    const char* formula;
    int calls;
  };
  const Row rows[] = {
      {"=EDATE(A1:A2,MONTHS())", 1},           {"=EDATE(A1,MONTHS())", 1},
      {"=EDATE(A1:A2,MONTHS()+0)", 1},         {"=WORKDAY.INTL(A1:B1,MONTHS(),MONTHS())", 2},
      {"=QUOTIENT(A1:A2,7)+SUM(MONTHS())", 1},
  };
  for (const Row& row : rows) {
    SCOPED_TRACE(row.formula);
    int calls = 0;
    Workbook wb = DateBook();
    HostFunctionSpec spec;
    spec.name = "MONTHS";
    spec.callback = &CountedMonths;
    spec.user_data = &calls;
    ASSERT_TRUE(wb.add_host_function(std::move(spec)).has_value());
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 4U, row.formula)));
    ASSERT_TRUE(static_cast<bool>(wb.ensure_calculated(default_registry())));
    EXPECT_EQ(calls, row.calls);
  }
  int calls = 0;
  Workbook wb = DateBook();
  HostFunctionSpec spec;
  spec.name = "MONTHS";
  spec.callback = &CountedMonths;
  spec.user_data = &calls;
  ASSERT_TRUE(wb.add_host_function(std::move(spec)).has_value());
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 4U, "=EDATE(A1:A2,MONTHS())")));
  ASSERT_TRUE(static_cast<bool>(wb.ensure_calculated(default_registry())));
  const Sheet& sheet = wb.sheet(0U);
  EXPECT_TRUE(sheet.resolve_cell_value(0U, 4U).is_error());
  EXPECT_EQ(sheet.resolve_cell_value(1U, 4U).as_number(), 40062.0);
  EXPECT_EQ(sheet.resolve_cell_value(2U, 4U).as_number(), 40290.0);
  EXPECT_EQ(sheet.resolve_cell_value(3U, 4U).as_number(), 40320.0);
}

// A function outside the pairing list, and a parameter outside a function's paired set, read as before.
TEST(AtpReferenceArgs, UnpairedFunctionsAndParametersKeepTheSlotError) {
  const Workbook wb = DateBook();
  const Value mround = EvalIn("=MROUND(C1:C2,{2;4;8})", wb);
  ASSERT_TRUE(mround.is_array());
  for (std::size_t i = 0; i < 3U; ++i) {
    ASSERT_TRUE(mround.as_array_cells()[i].is_error()) << i;
    EXPECT_EQ(mround.as_array_cells()[i].as_error(), ErrorCode::Value) << i;
  }
  // A holiday list keeps its reference; the paired start date still pairs.
  ExpectPaired(EvalIn("=WORKDAY(A1:B1,{1;2;3},C1:C2)", wb), 3U, 1U, {40002.0, 40105.0});
}

// An array literal where the callee does not lift (a holiday list, SERIESSUM's coefficients) takes no part in the
// pairing; a second one where it lifts leaves the slot's error.
TEST(AtpReferenceArgs, OnlyALiftedArrayLiteralPairs) {
  const Workbook wb = DateBook();
  ExpectPaired(EvalIn("=WORKDAY(A1:B1,{1;2;3},{7})", wb), 3U, 1U, {40002.0, 40105.0});
  // x^n + 2 x^(n+1): 7^2 + 2 * 7^3, then 3^3 + 2 * 3^4.
  ExpectPaired(EvalIn("=SERIESSUM(C1:C2,{1;2;3},1,{1,2})", wb), 3U, 1U, {735.0, 189.0});
  const Value both = EvalIn("=WORKDAY.INTL(A1:B1,{1;2;3},{1;2;3})", wb);
  EXPECT_TRUE(both.is_error() || (both.is_array() && both.as_array_cells()[1].is_error()));
}

// The pairing list, as captured: every function whose element 2 and later read a cell of the reference.
TEST(AtpReferenceArgs, PairedReferenceFunctionsAreListed) {
  const std::set<std::string> captured = {"ACCRINTM",     "AMORDEGRC",        "AMORLINC",  "BESSELI",   "BESSELJ",
                                          "BESSELK",      "BESSELY",          "COUPDAYBS", "COUPDAYS",  "COUPDAYSNC",
                                          "COUPNCD",      "COUPPCD",          "CUMIPMT",   "CUMPRINC",  "DELTA",
                                          "DISC",         "DOLLARDE",         "DOLLARFR",  "DURATION",  "EDATE",
                                          "EFFECT",       "EOMONTH",          "GESTEP",    "INTRATE",   "MDURATION",
                                          "NETWORKDAYS",  "NETWORKDAYS.INTL", "NOMINAL",   "ODDFPRICE", "ODDFYIELD",
                                          "ODDLPRICE",    "ODDLYIELD",        "PRICE",     "PRICEDISC", "PRICEMAT",
                                          "QUOTIENT",     "RECEIVED",         "SERIESSUM", "WEEKNUM",   "WORKDAY",
                                          "WORKDAY.INTL", "YEARFRAC",         "YIELD",     "YIELDDISC", "YIELDMAT"};
  // The workday family pairs its start date and day count only; the holiday list reads a range.
  const std::set<std::string> first_two = {"NETWORKDAYS", "NETWORKDAYS.INTL", "WORKDAY", "WORKDAY.INTL"};
  std::set<std::string> eager;
  default_registry().for_each_name(
      [](std::string_view name, void* out) {
        const FunctionDef* def = default_registry().lookup(name);
        if (def != nullptr && def->paired_params != ParamSet::kNone) {
          EXPECT_EQ(def->paired_params, ParamSet::kAll) << name;
          EXPECT_TRUE(lifts_array_at(*def, 0U)) << name;
          static_cast<std::set<std::string>*>(out)->emplace(name);
        }
      },
      &eager);
  std::set<std::string> listed = eager;
  for (const std::string& name : captured) {
    const LazyEntry* entry = find_lazy_entry(name);
    if (entry == nullptr) {
      EXPECT_TRUE(eager.count(name) == 1U) << name;
      continue;
    }
    const ParamSet want = first_two.count(name) == 1U ? ParamSet::kFirstAndSecond
                          : name == "SERIESSUM"       ? ParamSet::kFirstThree
                                                      : ParamSet::kAll;
    EXPECT_EQ(entry->paired_params, want) << name;
    // The array literal side is every position the reference side is, and more where the callee lifts more.
    for (std::uint32_t i = 0; i < 8U; ++i) {
      EXPECT_TRUE(!param_in_set(want, i) || lifts_array_at(*entry, i)) << name << " " << i;
    }
    listed.emplace(name);
  }
  EXPECT_EQ(listed, captured);
  // Every element of these is #VALUE!.
  for (const char* name : {"ACCRINT", "COUPNUM", "TBILLEQ", "TBILLPRICE", "TBILLYIELD"}) {
    ASSERT_NE(find_lazy_entry(name), nullptr) << name;
    EXPECT_EQ(find_lazy_entry(name)->paired_params, ParamSet::kNone) << name;
  }
}

}  // namespace
}  // namespace eval
}  // namespace formulon
