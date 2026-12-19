// An Analysis-ToolPak function reads each single-value argument as a value: a reference of more than one cell
// gives a plain #VALUE! rather than lifting the call over its cells, while an array lifts per element. A plain
// scalar function keeps lifting over a multi-cell reference.
// Excel behaviour: tests/oracle/cases/atp_reference_args.yaml.

#include <cstddef>
#include <cstdint>
#include <set>
#include <string>
#include <string_view>
#include <vector>

#include "eval/eval_context.h"
#include "eval/eval_state.h"
#include "eval/function_registry.h"
#include "eval/tree_walker.h"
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
        if (def == nullptr || !def->analysis_toolpak_args) {
          return;
        }
        auto* sets = static_cast<Sets*>(out);
        (def->accepts_ranges ? sets->ranges : sets->single).emplace(name);
      },
      &got);
  EXPECT_EQ(got.single, single_value);
  EXPECT_EQ(got.ranges, range_reading);
}

}  // namespace
}  // namespace eval
}  // namespace formulon
