//
// Unit tests for the tree-walk evaluator. Tests parse a formula source and
// evaluate the AST end-to-end, except where the tested NodeKind is not easy
// to emit through the parser (in which case the AST is built directly via
// the `make_*` factories).

#include "eval/tree_walker.h"

#include <cmath>
#include <iterator>
#include <limits>
#include <string>
#include <string_view>

#include "eval/eval_context.h"
#include "eval/eval_state.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "eval/tree_walker_lazy_table.h"
#include "gtest/gtest.h"
#include "parser/ast.h"
#include "parser/parser.h"
#include "sheet.h"
#include "util/test_eval_helpers.h"
#include "utils/arena.h"
#include "utils/strings.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

using formulon::test::EvalSource;

// ---------------------------------------------------------------------------
// Literals
// ---------------------------------------------------------------------------

TEST(TreeWalkerLiterals, NumberLiteral) {
  const Value v = EvalSource("=42");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 42.0);
}

TEST(TreeWalkerLiterals, BoolLiteral) {
  const Value v = EvalSource("=TRUE");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(TreeWalkerLiterals, TextLiteral) {
  const Value v = EvalSource("=\"hello\"");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "hello");
}

TEST(TreeWalkerLiterals, ErrorLiteral) {
  const Value v = EvalSource("=#DIV/0!");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(TreeWalkerLiterals, BlankFromFactory) {
  Arena ast_arena;
  Arena out_arena;
  parser::AstNode* node = parser::make_literal(ast_arena, Value::blank());
  ASSERT_NE(node, nullptr);
  const Value v = evaluate(*node, out_arena);
  EXPECT_TRUE(v.is_blank());
}

TEST(TreeWalkerResourceFailure, ArenaExhaustionMarksEvalState) {
  Arena parse_arena;
  parser::AstNode* root = parser::parse_strict("\"abc\"&\"def\"", parse_arena);
  ASSERT_NE(root, nullptr);

  // The capped arena fails before it can open its first (4 KiB) chunk. The
  // evaluator must not turn the failed string interning into a valid empty
  // string; it records the resource failure on the request state instead.
  Arena eval_arena(64, 63);
  Sheet sheet("Sheet1");
  EvalState state;
  const EvalContext ctx(sheet, state);
  const Value v = evaluate(*root, eval_arena, default_registry(), ctx);

  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
  EXPECT_TRUE(eval_arena.exhausted());
  EXPECT_TRUE(state.out_of_memory());
}

TEST(TreeWalkerResourceFailure, GridProjectionAllocationFailureReturnsNum) {
  // The literal itself is already backed by caller-owned storage, so the
  // output arena is untouched until terminal grid projection tries to clone
  // the marked blank cell. This keeps the failure isolated to that seam.
  const Value cell = Value::blank(BlankGridProjection::kValueArrayZero);
  const ArrayValue literal_array{1U, 1U, &cell};
  Arena parse_arena;
  parser::AstNode* root = parser::make_literal(parse_arena, Value::array(&literal_array));
  ASSERT_NE(root, nullptr);

  Arena eval_arena(64, 63);
  Sheet sheet("Sheet1");
  EvalState state;
  const EvalContext ctx(sheet, state);
  const Value v = evaluate(*root, eval_arena, default_registry(), ctx);

  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
  EXPECT_TRUE(eval_arena.exhausted());
  EXPECT_TRUE(state.out_of_memory());
}

// ---------------------------------------------------------------------------
// Unary operators
// ---------------------------------------------------------------------------

TEST(TreeWalkerUnary, UnaryPlus) {
  const Value v = EvalSource("=+5");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 5.0);
}

TEST(TreeWalkerUnary, UnaryMinus) {
  const Value v = EvalSource("=-5");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), -5.0);
}

TEST(TreeWalkerUnary, Percent) {
  const Value v = EvalSource("=50%");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.5);
}

TEST(TreeWalkerUnary, MinusOnBoolCoercesToOne) {
  const Value v = EvalSource("=-TRUE");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), -1.0);
}

TEST(TreeWalkerUnary, MinusOnNumericText) {
  const Value v = EvalSource("=-\"10\"");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), -10.0);
}

TEST(TreeWalkerUnary, OperandErrorPropagates) {
  const Value v = EvalSource("=-#DIV/0!");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

// ---------------------------------------------------------------------------
// Arithmetic
// ---------------------------------------------------------------------------

TEST(TreeWalkerArith, AddIntegers) {
  const Value v = EvalSource("=1+2");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 3.0);
}

TEST(TreeWalkerArith, SubMulDivPow) {
  EXPECT_EQ(EvalSource("=7-3").as_number(), 4.0);
  EXPECT_EQ(EvalSource("=2*3").as_number(), 6.0);
  EXPECT_EQ(EvalSource("=10/4").as_number(), 2.5);
  EXPECT_EQ(EvalSource("=2^10").as_number(), 1024.0);
}

TEST(TreeWalkerArith, PrecedenceMulOverAdd) {
  const Value v = EvalSource("=1+2*3");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 7.0);
}

TEST(TreeWalkerArith, ParensOverridePrecedence) {
  const Value v = EvalSource("=(1+2)*3");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 9.0);
}

// Excel snaps a near-zero cancellation to 0 only at an unparenthesised root
// `+` / `-`, when |result| <= 2^-50 * max(|a|, |b|). Mac Excel 365 values.
TEST(TreeWalkerArith, RootCancellationSnapsToZero) {
  for (const std::string_view source :
       {"=0.5-0.4-0.1", "=0.1+0.2-0.3", "=1E15+0.3-1E15", "=1-(1-2^-50)", "=(1+2^-50)-1", "=100-(100-100*2^-50)",
        "=-0.5+0.4+0.1", "=0.5-0.4-0.1*1", "=0.3/3-0.1"}) {
    const Value v = EvalSource(source);
    ASSERT_TRUE(v.is_number()) << source;
    EXPECT_EQ(v.as_number(), 0.0) << source;
    EXPECT_FALSE(std::signbit(v.as_number())) << source;
  }
}

TEST(TreeWalkerArith, CancellationKeptOffRootOrAboveThreshold) {
  struct Case {
    const char* source;
    double expected;
  };
  const Case cases[] = {
      {"=(0.5-0.4-0.1)", -2.7755575615628914e-17},        {"=1*(0.5-0.4-0.1)", -2.7755575615628914e-17},
      {"=0.5-0.4-0.1+0", -2.7755575615628914e-17},        {"=-(0.5-0.4-0.1)", 2.7755575615628914e-17},
      {"=ABS(0.5-0.4-0.1)", 2.7755575615628914e-17},      {"=IF(TRUE,0.5-0.4-0.1)", -2.7755575615628914e-17},
      {"=LET(x,0.5-0.4-0.1,x)", -2.7755575615628914e-17}, {"=1-(1-2^-49)", 1.7763568394002505e-15},
      {"=(1+2^-49)-1", 1.7763568394002505e-15},           {"=100-(100-100*2^-49)", 1.7053025658242404e-13},
  };
  for (const Case& c : cases) {
    const Value v = EvalSource(c.source);
    ASSERT_TRUE(v.is_number()) << c.source;
    EXPECT_EQ(v.as_number(), c.expected) << c.source;
  }
  const Value cmp = EvalSource("=0.5-0.4-0.1=0");
  ASSERT_TRUE(cmp.is_boolean());
  EXPECT_FALSE(cmp.as_boolean());
}

TEST(TreeWalkerArith, RootCancellationSnapsEachArrayCell) {
  const Value v = EvalSource("={0.5;1}-0.4-0.1");
  ASSERT_TRUE(v.is_array()) << v.debug_to_string();
  EXPECT_EQ(v.as_array()->cells[0].as_number(), 0.0);
  EXPECT_EQ(v.as_array()->cells[1].as_number(), 0.5);
  // A 1x1 array result: the cell shows its only element.
  const Value one = EvalSource("={0.5}*1-0.4-0.1");
  ASSERT_TRUE(one.is_array()) << one.debug_to_string();
  EXPECT_EQ(one.as_array()->cells[0].as_number(), 0.0);
  const Value paren = EvalSource("=({0.5}-0.4-0.1)");
  ASSERT_TRUE(paren.is_array()) << paren.debug_to_string();
  EXPECT_EQ(paren.as_array()->cells[0].as_number(), -2.7755575615628914e-17);
}

TEST(TreeWalkerArith, RootCancellationSnapsWholeColumns) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(-1.9999999999999998));
  wb.sheet(0).set_cell_value(0, 1, Value::number(-2.0));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 3, "=A:A-B:B")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 0, 4, "=A:A-B1")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(wb.sheet(0).resolve_cell_value(0, 3), Value::number(0.0));
  EXPECT_EQ(wb.sheet(0).resolve_cell_value(1, 3), Value::number(0.0));
  EXPECT_EQ(wb.sheet(0).resolve_cell_value(0, 4), Value::number(0.0));
  EXPECT_EQ(wb.sheet(0).resolve_cell_value(1, 4), Value::number(2.0));
}

TEST(TreeWalkerArith, AnOversizedLiftIsRefusedBeforeItIsBuilt) {
  Workbook wb = Workbook::create();
  for (const char* args : {"(A1:A20000,SEQUENCE(1,1000,0,0))", "(A1:A1048576,SEQUENCE(1,4096,0,0))"}) {
    const std::string tail(args);
    const Value lazy = formulon::test::EvalSourceIn("=VALUETOTEXT" + tail, wb, wb.sheet(0));
    EXPECT_EQ(lazy, formulon::test::EvalSourceIn("=ROUND" + tail, wb, wb.sheet(0))) << tail;
    EXPECT_FALSE(lazy.is_array()) << tail;
  }
}

TEST(TreeWalkerArith, RootCancellationSnapsCellOperands) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(-1.9999999999999998));
  wb.sheet(0).set_cell_value(0, 1, Value::number(-2.0));
  const Value v = formulon::test::EvalSourceIn("=A1-B1", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

// ---------------------------------------------------------------------------
// Coercion in arithmetic
// ---------------------------------------------------------------------------

TEST(TreeWalkerCoerce, NumericTextLhs) {
  const Value v = EvalSource("=\"2\"+3");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 5.0);
}

TEST(TreeWalkerCoerce, BoolPlusNumber) {
  EXPECT_EQ(EvalSource("=TRUE+1").as_number(), 2.0);
  EXPECT_EQ(EvalSource("=FALSE+1").as_number(), 1.0);
}

TEST(TreeWalkerCoerce, EmptyStringIsValueErrorInArith) {
  // Mac Excel 365: every numeric-coercion context rejects the literal
  // empty string with #VALUE!, arithmetic operators included. Blank cells
  // still coerce to 0 (separate ValueKind branch).
  const Value v = EvalSource("=\"\"+1");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(TreeWalkerCoerce, NonNumericTextIsValueError) {
  const Value v = EvalSource("=\"abc\"+1");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

// ---------------------------------------------------------------------------
// Concatenation
// ---------------------------------------------------------------------------

TEST(TreeWalkerConcat, TextText) {
  const Value v = EvalSource("=\"a\"&\"b\"");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "ab");
}

TEST(TreeWalkerConcat, NumberNumberProducesIntegerForm) {
  // Critical: the integer-fast-path in format_double must give "12", never
  // "1.0000002.000000".
  const Value v = EvalSource("=1&2");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "12");
}

TEST(TreeWalkerConcat, FractionalNumberWithText) {
  const Value v = EvalSource("=1.5&\"x\"");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "1.5x");
}

TEST(TreeWalkerConcat, BoolWithText) {
  const Value v = EvalSource("=TRUE&\" yes\"");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "TRUE yes");
}

TEST(TreeWalkerConcat, BlankLeftActsAsEmpty) {
  Arena ast_arena;
  Arena out_arena;
  parser::AstNode* lhs = parser::make_literal(ast_arena, Value::blank());
  parser::AstNode* rhs = parser::make_literal(ast_arena, Value::text("x"));
  parser::AstNode* node = parser::make_binary_op(ast_arena, parser::BinOp::Concat, lhs, rhs);
  ASSERT_NE(node, nullptr);
  const Value v = evaluate(*node, out_arena);
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "x");
}

// ---------------------------------------------------------------------------
// Numeric comparison
// ---------------------------------------------------------------------------

TEST(TreeWalkerCompare, NumericLess) {
  const Value v = EvalSource("=1<2");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(TreeWalkerCompare, NumericEq) {
  const Value v = EvalSource("=1=1");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(TreeWalkerCompare, NumericNotEq) {
  const Value v = EvalSource("=1<>2");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(TreeWalkerCompare, NumericGreaterEqual) {
  const Value v = EvalSource("=2>=2");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

// ---------------------------------------------------------------------------
// Cross-type comparison
// ---------------------------------------------------------------------------

TEST(TreeWalkerCompare, NumberLessThanText) {
  const Value v = EvalSource("=1<\"a\"");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(TreeWalkerCompare, TextLessThanBool) {
  const Value v = EvalSource("=\"z\"<FALSE");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(TreeWalkerCompare, TextEqualityIsCaseInsensitive) {
  const Value v = EvalSource("=\"abc\"=\"ABC\"");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

// ---------------------------------------------------------------------------
// Error propagation
// ---------------------------------------------------------------------------

TEST(TreeWalkerErrors, DivisionByZero) {
  const Value v = EvalSource("=1/0");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(TreeWalkerErrors, ZeroDivZeroIsDiv0) {
  const Value v = EvalSource("=0/0");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(TreeWalkerErrors, LeftMostWinsLhsError) {
  // Lhs error is returned even though rhs is also an error.
  const Value v = EvalSource("=#REF!+1");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

TEST(TreeWalkerErrors, RhsErrorPropagatesWhenLhsClean) {
  const Value v = EvalSource("=1+#REF!");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

TEST(TreeWalkerErrors, BothErrorsLeftMostWins) {
  const Value v = EvalSource("=#DIV/0!+#REF!");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(TreeWalkerErrors, ConcatPropagatesError) {
  const Value v = EvalSource("=#NAME?&\"x\"");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Name);
}

// ---------------------------------------------------------------------------
// Numeric overflow / domain errors
// ---------------------------------------------------------------------------

TEST(TreeWalkerNumeric, OverflowToNum) {
  const Value v = EvalSource("=9E307*10");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(TreeWalkerNumeric, NegativeBaseFractionalExponent) {
  // (-1)^0.5 -> NaN -> #NUM!
  const Value v = EvalSource("=(-1)^0.5");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(TreeWalkerNumeric, ZeroPowZeroIsNum) {
  // Excel reports #NUM! for 0^0 rather than the IEEE pow convention of 1.
  // This applies to both the `^` operator and the POWER() builtin via the
  // shared apply_pow helper.
  const Value v = EvalSource("=0^0");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

// ---------------------------------------------------------------------------
// Error-placeholder pathway
// ---------------------------------------------------------------------------

TEST(TreeWalkerPlaceholder, MalformedFormulaYieldsError) {
  // `=1++` triggers panic-mode recovery; the resulting AST contains an
  // ErrorPlaceholder that the evaluator must surface as #NAME?.
  Arena parse_arena;
  Arena eval_arena;
  parser::Parser p("=1++", parse_arena);
  parser::AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  // We do not assert on errors().empty(): the parser is expected to record
  // diagnostics here. We only care that evaluation surfaces an error Value.
  const Value v = evaluate(*root, eval_arena);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Name);
}

// ---------------------------------------------------------------------------
// Unsupported NodeKinds return the correct sentinel
// ---------------------------------------------------------------------------

TEST(TreeWalkerUnsupported, RefReturnsName) {
  const Value v = EvalSource("=A1");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Name);
}

TEST(TreeWalkerUnsupported, UnknownCallReturnsName) {
  const Value v = EvalSource("=NOT_A_REAL_FUNCTION(1,2)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Name);
}

TEST(TreeWalkerUnsupported, ArrayLiteralMaterializesArray) {
  const Value v = EvalSource("={1,2}");
  ASSERT_TRUE(v.is_array());
  const ArrayValue* arr = v.as_array();
  ASSERT_EQ(arr->rows, 1u);
  ASSERT_EQ(arr->cols, 2u);
  EXPECT_EQ(arr->cells[0], Value::number(1.0));
  EXPECT_EQ(arr->cells[1], Value::number(2.0));
}

TEST(TreeWalkerUnsupported, RangeOpUnboundContextIsName) {
  // With no sheet bound the top-left endpoint reference resolves to
  // #NAME? -- the dynamic-array spill anchor still falls through
  // EvalContext::resolve_ref, which surfaces #NAME? on the unbound shape.
  Arena ast_arena;
  Arena out_arena;
  parser::Parser p("=A1:B2", ast_arena);
  parser::AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  const Value v = evaluate(*root, out_arena);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Name);
}

// ---------------------------------------------------------------------------
// Implicit intersection
// ---------------------------------------------------------------------------

TEST(TreeWalkerIntersection, AtIsIdentityForScalar) {
  const Value v = EvalSource("=@1");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1.0);
}

// ---------------------------------------------------------------------------
// Reference resolution via `EvalContext`
// ---------------------------------------------------------------------------

// Mirrors `EvalSource` but binds an `EvalContext` to `sheet` so local A1
// references in `src` resolve against the supplied sheet.
Value EvalInSheet(const Sheet& sheet, std::string_view src) {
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
  EvalContext ctx(sheet);
  return evaluate(*root, eval_arena, default_registry(), ctx);
}

TEST(TreeWalkerRefs, LiteralCellPlusOne) {
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::number(41.0));
  const Value v = EvalInSheet(sheet, "=A1+1");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 42.0);
}

TEST(TreeWalkerRefs, EmptyCellPlusOne) {
  Sheet sheet("Sheet1");
  const Value v = EvalInSheet(sheet, "=A1+1");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1.0);
}

TEST(TreeWalkerRefs, TwoCellSum) {
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::number(10.0));
  sheet.set_cell_value(0, 1, Value::number(32.0));
  const Value v = EvalInSheet(sheet, "=A1+B1");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 42.0);
}

TEST(TreeWalkerRefs, TextCellCoercedInArithmetic) {
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::text("5"));
  const Value v = EvalInSheet(sheet, "=A1+1");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 6.0);
}

TEST(TreeWalkerRefs, TextCellConcatenation) {
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::text("hi"));
  const Value v = EvalInSheet(sheet, "=A1&\"!\"");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "hi!");
}

TEST(TreeWalkerRefs, BoolCellInArithmetic) {
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::boolean(true));
  const Value v = EvalInSheet(sheet, "=A1+1");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(TreeWalkerRefs, ErrorCellPropagates) {
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::error(ErrorCode::Div0));
  const Value v = EvalInSheet(sheet, "=A1+1");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(TreeWalkerRefs, CrossSheetReturnsRef) {
  Sheet sheet("Sheet1");
  const Value v = EvalInSheet(sheet, "=Sheet2!A1");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

TEST(TreeWalkerRefs, WholeRowStandingAloneSpillsDeclaredRectangle) {
  // A bare whole-axis reference is a spilling expression: its value is the
  // array of the declared rectangle (the full grid width for a row span),
  // not the populated extent and not an implicit intersection. The
  // footprint and `#SPILL!` consequences are covered in
  // `whole_axis_spill_test.cpp`, which drives the committing recalc path.
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::number(7.0));
  const Value v = EvalInSheet(sheet, "=1:1");
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_rows(), 1U);
  EXPECT_EQ(v.as_array_cols(), Sheet::kMaxCols);
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 7.0);
  EXPECT_EQ(v.as_array_cells()[1].as_number(), 0.0);
}

TEST(TreeWalkerRefs, WholeColumnBehindAnOperatorKeepsDeclaredShape) {
  // An operand keeps the declared rectangle too: `A:C+1` is 1048576x3, the
  // unused cells being blank + 1 = 1.
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::number(7.0));
  const Value v = EvalInSheet(sheet, "=A:C+1");
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_rows(), Sheet::kMaxRows);
  EXPECT_EQ(v.as_array_cols(), 3U);
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 8.0);
  EXPECT_EQ(v.as_array_cells()[1].as_number(), 1.0);
  EXPECT_EQ(v.as_array_cells()[v.as_array_rows() * 3U - 1U].as_number(), 1.0);
}

TEST(TreeWalkerRefs, RefInIfBranch) {
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::number(7.0));
  const Value v = EvalInSheet(sheet, "=IF(TRUE,A1,0)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 7.0);
}

TEST(TreeWalkerRefs, RefInSumCall) {
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::number(3.0));
  const Value v = EvalInSheet(sheet, "=SUM(A1,4)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 7.0);
}

TEST(TreeWalkerRefs, NoContextStillNameError) {
  // The legacy two-arg overload must continue to surface #NAME? for any ref,
  // since its default context has no bound sheet.
  Arena parse_arena;
  Arena eval_arena;
  parser::Parser p("=A1+1", parse_arena);
  parser::AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  const Value v = evaluate(*root, eval_arena, default_registry());
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Name);
}

// ---------------------------------------------------------------------------
// Recursive formula-cell evaluation through the full pipeline
// ---------------------------------------------------------------------------

// Parses `src` and evaluates it through the full pipeline with a bound
// `EvalState`, so any reference to a formula cell in `sheet` recurses into
// the target cell's `formula_text`.
Value EvalInSheetWithState(const Sheet& sheet, std::string_view src) {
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
  const EvalContext ctx(sheet, state);
  return evaluate(*root, eval_arena, default_registry(), ctx);
}

TEST(TreeWalkerFormulaRefs, FormulaCellInArithmetic) {
  Sheet sheet("Sheet1");
  sheet.set_cell_formula(0, 0, "=10");
  const Value v = EvalInSheetWithState(sheet, "=A1+32");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 42.0);
}

TEST(TreeWalkerFormulaRefs, ChainedFormulasInSum) {
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::number(5.0));
  sheet.set_cell_formula(1, 0, "=A1+1");
  sheet.set_cell_formula(2, 0, "=A2*2");
  const Value v = EvalInSheetWithState(sheet, "=A3+1");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 13.0);
}

TEST(TreeWalkerFormulaRefs, CellReadingItselfResolvesToZero) {
  // A1 is the only member of its cycle, which Excel leaves at 0.
  Sheet sheet("Sheet1");
  sheet.set_cell_formula(0, 0, "=A1+1");
  const Value v = EvalInSheetWithState(sheet, "=A1");
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(TreeWalkerFormulaRefs, FormulaErrorPropagatesThroughArith) {
  Sheet sheet("Sheet1");
  sheet.set_cell_formula(0, 0, "=1/0");
  const Value v = EvalInSheetWithState(sheet, "=A1+1");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(TreeWalkerFormulaRefs, FormulaTextResultConcat) {
  Sheet sheet("Sheet1");
  sheet.set_cell_formula(0, 0, "=\"hi\"");
  const Value v = EvalInSheetWithState(sheet, "=A1&\"!\"");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "hi!");
}

// ---------------------------------------------------------------------------
// RangeOp argument expansion in aggregator calls
// ---------------------------------------------------------------------------

TEST(TreeWalkerRanges, SumThreeCellColumn) {
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::number(1.0));
  sheet.set_cell_value(1, 0, Value::number(2.0));
  sheet.set_cell_value(2, 0, Value::number(3.0));
  const Value v = EvalInSheet(sheet, "=SUM(A1:A3)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 6.0);
}

TEST(TreeWalkerRanges, SumTwoByTwo) {
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::number(1.0));
  sheet.set_cell_value(0, 1, Value::number(2.0));
  sheet.set_cell_value(1, 0, Value::number(3.0));
  sheet.set_cell_value(1, 1, Value::number(4.0));
  const Value v = EvalInSheet(sheet, "=SUM(A1:B2)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 10.0);
}

TEST(TreeWalkerRanges, SumWithBlankInMiddle) {
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::number(5.0));
  // A2 is intentionally blank; SUM treats blank as 0.
  sheet.set_cell_value(2, 0, Value::number(7.0));
  const Value v = EvalInSheet(sheet, "=SUM(A1:A3)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 12.0);
}

TEST(TreeWalkerRanges, AverageOverThree) {
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::number(3.0));
  // A2 is blank; the range provenance filter drops blank cells before the
  // AVERAGE impl runs, so the divisor is 2 (matches Excel).
  sheet.set_cell_value(2, 0, Value::number(9.0));
  const Value v = EvalInSheet(sheet, "=AVERAGE(A1:A3)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 6.0);
}

TEST(TreeWalkerRanges, MinOverThree) {
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::number(5.0));
  sheet.set_cell_value(1, 0, Value::number(-1.0));
  sheet.set_cell_value(2, 0, Value::number(3.0));
  const Value v = EvalInSheet(sheet, "=MIN(A1:A3)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), -1.0);
}

TEST(TreeWalkerRanges, MaxOverThree) {
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::number(5.0));
  sheet.set_cell_value(1, 0, Value::number(-1.0));
  sheet.set_cell_value(2, 0, Value::number(9.0));
  const Value v = EvalInSheet(sheet, "=MAX(A1:A3)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 9.0);
}

TEST(TreeWalkerRanges, ProductOverThree) {
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::number(2.0));
  sheet.set_cell_value(1, 0, Value::number(3.0));
  sheet.set_cell_value(2, 0, Value::number(4.0));
  const Value v = EvalInSheet(sheet, "=PRODUCT(A1:A3)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 24.0);
}

TEST(TreeWalkerRanges, MixedRangeAndScalar) {
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::number(1.0));
  sheet.set_cell_value(1, 0, Value::number(2.0));
  sheet.set_cell_value(2, 0, Value::number(3.0));
  sheet.set_cell_value(0, 1, Value::number(10.0));
  const Value v = EvalInSheet(sheet, "=SUM(A1:A3, B1)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 16.0);
}

TEST(TreeWalkerRanges, ErrorCellPropagates) {
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::number(1.0));
  sheet.set_cell_value(1, 0, Value::error(ErrorCode::Div0));
  sheet.set_cell_value(2, 0, Value::number(3.0));
  const Value v = EvalInSheet(sheet, "=SUM(A1:A3)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(TreeWalkerRanges, TextCellInRangeIsSkipped) {
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::number(1.0));
  sheet.set_cell_value(1, 0, Value::text("hello"));
  sheet.set_cell_value(2, 0, Value::number(3.0));
  // The range provenance filter drops text cells silently for SUM / AVERAGE
  // / MIN / MAX / PRODUCT, matching Excel. A text *literal* passed directly
  // (=SUM(1,"hello",3)) still surfaces #VALUE!.
  const Value v = EvalInSheet(sheet, "=SUM(A1:A3)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 4.0);
}

TEST(TreeWalkerRanges, CrossSheetRangeReturnsRef) {
  Sheet sheet("Sheet1");
  const Value v = EvalInSheet(sheet, "=SUM(Sheet2!A1:A3)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

TEST(TreeWalkerRanges, WholeColumnEmptySheetSumsToZero) {
  // A whole-column aggregate over an empty sheet clamps to no cells and
  // sums to 0 without walking the full column.
  Sheet sheet("Sheet1");
  const Value v = EvalInSheet(sheet, "=SUM(A:A)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(TreeWalkerRanges, WholeColumnSumsPopulatedCells) {
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::number(1.0));
  sheet.set_cell_value(1, 0, Value::number(2.0));
  sheet.set_cell_value(2, 0, Value::number(3.0));
  const Value v = EvalInSheet(sheet, "=SUM(A:A)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 6.0);
}

TEST(TreeWalkerRanges, WholeColumnAndRowAggregatesIncludeSpillPhantoms) {
  Sheet sheet("Sheet1");
  ASSERT_TRUE(sheet.commit_spill(
      0U, 0U, 5U, 1U,
      {Value::number(1.0), Value::number(2.0), Value::number(3.0), Value::number(4.0), Value::number(5.0)}));

  const Value sum_col = EvalInSheet(sheet, "=SUM(A:A)");
  const Value count_col = EvalInSheet(sheet, "=COUNT(A:A)");
  const Value sum_row = EvalInSheet(sheet, "=SUM(2:2)");
  ASSERT_TRUE(sum_col.is_number());
  ASSERT_TRUE(count_col.is_number());
  ASSERT_TRUE(sum_row.is_number());
  EXPECT_EQ(sum_col.as_number(), 15.0);
  EXPECT_EQ(count_col.as_number(), 5.0);
  EXPECT_EQ(sum_row.as_number(), 2.0);
}

TEST(TreeWalkerRanges, PhantomOnlyWholeColumnUsesSpillRectangleExtent) {
  Sheet sheet("Sheet1");
  // Column B has no stored slots: every value there is a spill phantom.
  ASSERT_TRUE(sheet.commit_spill(0U, 0U, 3U, 2U,
                                 {Value::number(1.0), Value::number(2.0), Value::number(3.0), Value::number(4.0),
                                  Value::number(5.0), Value::number(6.0)}));
  const Value sum = EvalInSheet(sheet, "=SUM(B:B)");
  const Value count = EvalInSheet(sheet, "=COUNT(B:B)");
  ASSERT_TRUE(sum.is_number());
  ASSERT_TRUE(count.is_number());
  EXPECT_EQ(sum.as_number(), 12.0);
  EXPECT_EQ(count.as_number(), 3.0);
}

TEST(TreeWalkerRanges, ThreeDWholeColumnAggregatesSpillPhantomsOnEverySheet) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");
  wb.add_sheet("Sheet3");
  ASSERT_TRUE(wb.sheet(0).commit_spill(0U, 0U, 3U, 2U,
                                       {Value::number(1.0), Value::number(2.0), Value::number(3.0), Value::number(4.0),
                                        Value::number(5.0), Value::number(6.0)}));
  ASSERT_TRUE(wb.sheet(1).commit_spill(0U, 0U, 3U, 2U,
                                       {Value::number(7.0), Value::number(8.0), Value::number(9.0), Value::number(10.0),
                                        Value::number(11.0), Value::number(12.0)}));
  ASSERT_TRUE(wb.sheet(2).commit_spill(0U, 0U, 3U, 2U,
                                       {Value::number(13.0), Value::number(14.0), Value::number(15.0),
                                        Value::number(16.0), Value::number(17.0), Value::number(18.0)}));

  Arena parse_arena;
  Arena eval_arena;
  parser::Parser parser("=SUM(Sheet1:Sheet3!B:B)", parse_arena);
  parser::AstNode* root = parser.parse();
  ASSERT_NE(root, nullptr);
  EvalState state;
  const EvalContext ctx(wb, wb.sheet(0), state);
  const Value sum = evaluate(*root, eval_arena, default_registry(), ctx);
  ASSERT_TRUE(sum.is_number());
  EXPECT_EQ(sum.as_number(), 90.0);
}

TEST(TreeWalkerRanges, MultiColumnWholeRangeSums) {
  // `A:C` spans columns A..C; SUM aggregates every populated cell.
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::number(1.0));    // A1
  sheet.set_cell_value(1, 1, Value::number(10.0));   // B2
  sheet.set_cell_value(0, 2, Value::number(100.0));  // C1
  const Value v = EvalInSheet(sheet, "=SUM(A:C)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 111.0);
}

TEST(TreeWalkerRanges, WholeRowCountsPopulatedCells) {
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::number(1.0));    // A1
  sheet.set_cell_value(0, 2, Value::number(100.0));  // C1
  const Value v = EvalInSheet(sheet, "=COUNTA(1:1)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(TreeWalkerRanges, MixedWholeColumnAndRowSum) {
  // `SUM(A:A, 1:1)` mixes a whole-column and a whole-row reference.
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::number(1.0));    // A1 (in both)
  sheet.set_cell_value(1, 0, Value::number(2.0));    // A2 (column only)
  sheet.set_cell_value(0, 2, Value::number(100.0));  // C1 (row only)
  const Value v = EvalInSheet(sheet, "=SUM(A:A,1:1)");
  ASSERT_TRUE(v.is_number());
  // Column A: 1 + 2 = 3; Row 1: 1 + 100 = 101; total 104.
  EXPECT_EQ(v.as_number(), 104.0);
}

TEST(TreeWalkerRanges, WholeColumnIndexPreservesPosition) {
  // INDEX over a whole column must keep positional origin at row 1, so
  // INDEX(A:A, 2) is A2 even though row 1 is the first populated row.
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::number(11.0));  // A1
  sheet.set_cell_value(1, 0, Value::number(22.0));  // A2
  const Value v = EvalInSheet(sheet, "=INDEX(A:A,2)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 22.0);
}

TEST(TreeWalkerRanges, ReversedRangeSameResult) {
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::number(1.0));
  sheet.set_cell_value(1, 0, Value::number(2.0));
  sheet.set_cell_value(2, 0, Value::number(3.0));
  const Value forward = EvalInSheet(sheet, "=SUM(A1:A3)");
  const Value reversed = EvalInSheet(sheet, "=SUM(A3:A1)");
  ASSERT_TRUE(forward.is_number());
  ASSERT_TRUE(reversed.is_number());
  EXPECT_EQ(reversed.as_number(), forward.as_number());
}

TEST(TreeWalkerRanges, RangeInNonAggregatorSpills) {
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::number(1.0));
  sheet.set_cell_value(1, 0, Value::number(2.0));
  // A3 is left blank. LEN is not range-aware: under Excel 365 dynamic-array
  // semantics the bare RangeOp argument spills the scalar impl element-wise
  // over A1:A3, producing a 3x1 array whose anchor (top-left) is LEN("1")=1.
  // LEN of the blank A3 coerces to "" -> 0.
  const Value v = EvalInSheet(sheet, "=LEN(A1:A3)");
  ASSERT_TRUE(v.is_array());
  const ArrayValue* arr = v.as_array();
  ASSERT_EQ(arr->rows, 3u);
  ASSERT_EQ(arr->cols, 1u);
  ASSERT_TRUE(arr->cells[0].is_number());
  EXPECT_EQ(arr->cells[0].as_number(), 1.0);
  ASSERT_TRUE(arr->cells[1].is_number());
  EXPECT_EQ(arr->cells[1].as_number(), 1.0);
  ASSERT_TRUE(arr->cells[2].is_number());
  EXPECT_EQ(arr->cells[2].as_number(), 0.0);
}

TEST(TreeWalkerRanges, CycleViaAggregatorResolvesToZero) {
  Sheet sheet("Sheet1");
  // A1 aggregates a range that includes itself; EvalState catches the
  // re-entry on A1, the only member of the cycle, which Excel leaves at 0
  // whatever the rest of the range holds.
  sheet.set_cell_formula(0, 0, "=SUM(A1:A3)");
  sheet.set_cell_value(1, 0, Value::number(2.0));
  sheet.set_cell_value(2, 0, Value::number(3.0));
  const Value v = EvalInSheetWithState(sheet, "=A1");
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 0.0);
}

// ---------------------------------------------------------------------------
// _xlfn. / _xlfn._xlws. prefix stripping
// ---------------------------------------------------------------------------
//
// The xlsx format tags post-2007 functions with `_xlfn.` and modern
// worksheet-only ones with `_xlfn._xlws.` as a storage-side compatibility
// marker. Dispatch must treat those the same as the bare name.

TEST(TreeWalkerXlfnPrefix, EagerRegistryName) {
  // `CONCAT` is a regular (eager) entry in the function registry.
  const Value bare = EvalSource("=CONCAT(\"a\",\"b\",\"c\")");
  const Value tagged = EvalSource("=_xlfn.CONCAT(\"a\",\"b\",\"c\")");
  ASSERT_TRUE(bare.is_text());
  ASSERT_TRUE(tagged.is_text());
  EXPECT_EQ(bare.as_text(), tagged.as_text());
}

TEST(TreeWalkerXlfnPrefix, LazyDispatchName) {
  // `IFS` is handled through the lazy dispatch table.
  const Value bare = EvalSource("=IFS(TRUE,1,TRUE,2)");
  const Value tagged = EvalSource("=_xlfn.IFS(TRUE,1,TRUE,2)");
  ASSERT_TRUE(bare.is_number());
  ASSERT_TRUE(tagged.is_number());
  EXPECT_EQ(bare.as_number(), tagged.as_number());
}

TEST(TreeWalkerLazyDispatch, TableIsSortedAndSearchesCaseInsensitively) {
  const char* const* names = lazy_form_names();
  for (std::size_t i = 1; names[i] != nullptr; ++i) {
    EXPECT_LT(strings::case_insensitive_compare(names[i - 1], names[i]), 0) << names[i - 1] << ", " << names[i];
  }
  EXPECT_NE(find_lazy_impl("areas"), nullptr);
  EXPECT_NE(find_lazy_impl("DAVERAGE"), nullptr);
  EXPECT_NE(find_lazy_impl("irr"), nullptr);
  EXPECT_EQ(find_lazy_impl("NOT_A_LAZY_FUNCTION"), nullptr);
}

TEST(TreeWalkerXlfnPrefix, XlwsPrefixedName) {
  // `_xlfn._xlws.` is the double-prefix form used for worksheet-only modern
  // functions; still an eager registry name (`SORT` chosen as an available
  // case-compat sample — fall through to #NAME? if unimplemented is fine).
  const Value tagged_ifs = EvalSource("=_xlfn._xlws.IFS(TRUE,1,TRUE,2)");
  const Value bare_ifs = EvalSource("=IFS(TRUE,1,TRUE,2)");
  ASSERT_TRUE(bare_ifs.is_number());
  ASSERT_TRUE(tagged_ifs.is_number());
  EXPECT_EQ(bare_ifs.as_number(), tagged_ifs.as_number());
}

TEST(TreeWalkerXlfnPrefix, UnknownAfterStripStillNameError) {
  // Stripping the prefix must not mask a genuinely unknown function.
  const Value v = EvalSource("=_xlfn.NOSUCHFN(1)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Name);
}

// Mac Excel 365: an array in any lifted argument keeps the result an array, 1x1 included (TYPE 64).
TEST(TreeWalkerLift, OneByOneArrayArgumentKeepsAnArrayResult) {
  for (const char* src : {"=ABS({1})", "=LEN({\"ab\"})", "=ROUND({1.5},0)", "=ROUND(1.5,{0})", "=ROUND({1.5},{0})",
                          "=ISNUMBER({1})", "=NOT({TRUE})", "=UPPER({\"a\"})", "=ABS(SEQUENCE(1))",
                          "=LET(v,{1},ABS(v))", "=LET(f,LAMBDA(x,ABS(x)),f({1}))", "=ABS(ABS({1}))"}) {
    const Value v = EvalSource(src);
    ASSERT_TRUE(v.is_array()) << src << " " << v.debug_to_string();
    EXPECT_EQ(v.as_array()->rows, 1U) << src;
    EXPECT_EQ(v.as_array()->cols, 1U) << src;
  }
  for (const char* src : {"=TYPE(ABS({1}))", "=TYPE(ROUND(1.5,{0}))", "=TYPE(ISNUMBER({1}))", "=TYPE(UPPER({\"a\"}))",
                          "=TYPE(ABS(ABS({1})))"}) {
    const Value v = EvalSource(src);
    ASSERT_TRUE(v.is_number()) << src << " " << v.debug_to_string();
    EXPECT_EQ(v.as_number(), 64.0) << src;
  }
  const Value is_num = EvalSource("=ISNUMBER(ABS({1}))");
  ASSERT_TRUE(is_num.is_array()) << is_num.debug_to_string();
  EXPECT_TRUE(is_num.as_array()->cells[0].as_boolean());
}

// A 1x1 range argument, INDEX into an array and a reducer are single values (TYPE 1).
TEST(TreeWalkerLift, SingleCellSourcesStayScalar) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0, 0, Value::number(-2.0));
  for (const char* src : {"=TYPE(ABS(A1:A1))", "=TYPE(ABS(A1))", "=TYPE(ABS(ABS(A1:A1)))", "=TYPE(ROUND(A1:A1,0))",
                          "=TYPE(LEN(A1:A1))", "=TYPE(INDEX({1},1))", "=TYPE(ABS(INDEX({1},1)))", "=TYPE(SUM({1}))"}) {
    const Value v = formulon::test::EvalSourceIn(src, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_number()) << src << " " << v.debug_to_string();
    EXPECT_EQ(v.as_number(), 1.0) << src;
  }
  const Value rows = EvalSource("=ROWS(ABS({1;2}))");
  ASSERT_TRUE(rows.is_number());
  EXPECT_EQ(rows.as_number(), 2.0);
}

// Mac Excel 365: a 1x1 reference lifts as a single cell -- a spill reference, a name, TAKE / DROP / OFFSET /
// XLOOKUP over a range -- while a 1x1 array value (a FILTER result with one row left) stays an array.
TEST(TreeWalkerLift, OneByOneReferencesLiftAsCellsAndArrayValuesStayArrays) {
  Workbook wb = Workbook::create();
  Sheet& ws = wb.sheet(0);
  ws.set_cell_value(0, 0, Value::number(-2.0));
  ws.set_cell_value(1, 0, Value::number(1.0));
  ws.set_cell_value(0, 1, Value::number(3.0));
  ws.set_cell_value(1, 1, Value::number(4.0));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 2U, "=SEQUENCE(1)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("nm", "Sheet1!$A$1:$A$1")));
  struct Case {
    const char* formula;
    double type;
  };
  const Case cases[] = {
      {"=TYPE(C1#)", 1.0},
      {"=TYPE(nm)", 1.0},
      {"=TYPE(TAKE(A1:B2,1,1))", 1.0},
      {"=TYPE(DROP(A1:B2,1,1))", 1.0},
      {"=TYPE(ABS(C1#))", 1.0},
      {"=TYPE(ABS(TAKE(A1:B2,1,1)))", 1.0},
      {"=TYPE(ABS(DROP(A1:B2,1,1)))", 1.0},
      {"=TYPE(ABS(nm))", 1.0},
      {"=TYPE(ABS(OFFSET(A1,0,0,1,1)))", 1.0},
      {"=TYPE(ABS(XLOOKUP(1,A1:A2,A1:A2)))", 1.0},
      {"=TYPE(LARGE({1,2},{1}))", 64.0},
      {"=TYPE(ABS(CHOOSECOLS(A1:B2,1)))", 64.0},
      {"=TYPE(ABS(INDEX(A1:B2,1,0)))", 64.0},
      {"=TYPE(ABS(FILTER(A1:A2,A1:A2>0)))", 64.0},
  };
  std::uint32_t row = 10;
  for (const Case& c : cases) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row++, 0U, c.formula))) << c.formula;
  }
  // ISREF: a spill reference and TAKE / DROP over a range are references; TAKE over an array value is not.
  const char* const refs[] = {"=ISREF(C1#)", "=ISREF(TAKE(A1:B2,1,1))", "=ISREF(DROP(A1:B2,1,1))",
                              "=ISREF(TAKE({1,2},1))"};
  const bool ref_expected[] = {true, true, true, false};
  for (const char* f : refs) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row++, 0U, f))) << f;
  }
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  row = 10;
  for (const Case& c : cases) {
    const Value v = wb.sheet(0).resolve_cell_value(row++, 0);
    ASSERT_TRUE(v.is_number()) << c.formula << " " << v.debug_to_string();
    EXPECT_EQ(v.as_number(), c.type) << c.formula;
  }
  for (std::size_t i = 0; i < std::size(refs); ++i) {
    const Value v = wb.sheet(0).resolve_cell_value(row++, 0);
    ASSERT_TRUE(v.is_boolean()) << refs[i] << " " << v.debug_to_string();
    EXPECT_EQ(v.as_boolean(), ref_expected[i]) << refs[i];
  }
}

}  // namespace
}  // namespace eval
}  // namespace formulon
