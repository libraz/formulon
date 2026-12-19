//
// End-to-end tests for the info / type-query built-in functions:
// ISNUMBER, ISTEXT, ISBLANK, ISLOGICAL, ISERROR, ISERR, ISNA, N, T.
//
// The IS* family is registered with `propagate_errors = false` so the
// dispatcher in `tree_walker` hands them error-typed inputs verbatim;
// these tests pin both the per-kind result table and the
// error-passthrough behaviour. `N` and `T` propagate errors; their tests
// confirm that as well as the per-kind coercion table, and that `N` reads a
// reference argument's first cell.
//
// Most cases are exercised end-to-end via `EvalSource` (parse + evaluate)
// so the dispatcher path is in scope. ISBLANK's TRUE case is exercised by
// invoking the impl directly through the registry, because the formula
// grammar has no syntax for a Blank literal.

#include <cstdint>
#include <string_view>

#include "eval/function_registry.h"
#include "eval/tree_walker.h"
#include "gtest/gtest.h"
#include "parser/ast.h"
#include "parser/parser.h"
#include "util/test_eval_helpers.h"
#include "utils/arena.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

using formulon::test::EvalSource;
using formulon::test::EvalSourceIn;

// Invokes a registered function impl directly with a single argument.
// Used for cases that cannot be expressed in formula syntax (notably the
// Blank scalar, which has no literal form).
Value CallSingle(std::string_view name, const Value& arg) {
  static thread_local Arena arena;
  arena.reset();
  const FunctionDef* def = default_registry().lookup(name);
  EXPECT_NE(def, nullptr) << "function not registered: " << name;
  if (def == nullptr) {
    return Value::error(ErrorCode::Name);
  }
  return def->impl(&arg, 1u, arena);
}

// ---------------------------------------------------------------------------
// ISNUMBER
// ---------------------------------------------------------------------------

TEST(BuiltinsIsNumber, NumberLiteralIsTrue) {
  const Value v = EvalSource("=ISNUMBER(1)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(BuiltinsIsNumber, NegativeFractionIsTrue) {
  const Value v = EvalSource("=ISNUMBER(-3.14)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(BuiltinsIsNumber, TextIsFalse) {
  const Value v = EvalSource("=ISNUMBER(\"1\")");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

TEST(BuiltinsIsNumber, BoolIsFalse) {
  const Value v = EvalSource("=ISNUMBER(TRUE)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

TEST(BuiltinsIsNumber, ErrorIsFalseNotPropagated) {
  // Confirms `propagate_errors = false`: the error must reach the body and
  // surface as boolean FALSE, not as #DIV/0!.
  const Value v = EvalSource("=ISNUMBER(#DIV/0!)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

TEST(BuiltinsIsNumber, BlankInputIsFalse) {
  const Value v = CallSingle("ISNUMBER", Value::blank());
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

TEST(BuiltinsIsNumber, ZeroArgsIsArityViolation) {
  const Value v = EvalSource("=ISNUMBER()");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsIsNumber, TwoArgsIsArityViolation) {
  const Value v = EvalSource("=ISNUMBER(1, 2)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

// ---------------------------------------------------------------------------
// ISTEXT
// ---------------------------------------------------------------------------

TEST(BuiltinsIsText, TextLiteralIsTrue) {
  const Value v = EvalSource("=ISTEXT(\"hello\")");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(BuiltinsIsText, EmptyTextIsTrue) {
  const Value v = EvalSource("=ISTEXT(\"\")");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(BuiltinsIsText, NumberIsFalse) {
  const Value v = EvalSource("=ISTEXT(1)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

TEST(BuiltinsIsText, BoolIsFalse) {
  const Value v = EvalSource("=ISTEXT(FALSE)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

TEST(BuiltinsIsText, ErrorIsFalseNotPropagated) {
  const Value v = EvalSource("=ISTEXT(#DIV/0!)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

TEST(BuiltinsIsText, BlankInputIsFalse) {
  const Value v = CallSingle("ISTEXT", Value::blank());
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

// ---------------------------------------------------------------------------
// ISBLANK
// ---------------------------------------------------------------------------

TEST(BuiltinsIsBlank, BlankInputIsTrue) {
  // The grammar has no Blank literal; invoke the impl directly.
  const Value v = CallSingle("ISBLANK", Value::blank());
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(BuiltinsIsBlank, EmptyTextIsFalse) {
  // Excel quirk: "" is Text, not Blank.
  const Value v = EvalSource("=ISBLANK(\"\")");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

TEST(BuiltinsIsBlank, NumberIsFalse) {
  const Value v = EvalSource("=ISBLANK(0)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

TEST(BuiltinsIsBlank, BoolIsFalse) {
  const Value v = EvalSource("=ISBLANK(FALSE)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

TEST(BuiltinsIsBlank, ErrorIsFalseNotPropagated) {
  const Value v = EvalSource("=ISBLANK(#DIV/0!)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

// ---------------------------------------------------------------------------
// ISLOGICAL
// ---------------------------------------------------------------------------

TEST(BuiltinsIsLogical, TrueLiteralIsTrue) {
  const Value v = EvalSource("=ISLOGICAL(TRUE)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(BuiltinsIsLogical, FalseLiteralIsTrue) {
  const Value v = EvalSource("=ISLOGICAL(FALSE)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(BuiltinsIsLogical, NumberZeroIsFalse) {
  // Numeric 0 is NOT Bool: only the actual TRUE/FALSE booleans qualify.
  const Value v = EvalSource("=ISLOGICAL(0)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

TEST(BuiltinsIsLogical, NumberOneIsFalse) {
  const Value v = EvalSource("=ISLOGICAL(1)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

TEST(BuiltinsIsLogical, NumericTextIsFalse) {
  const Value v = EvalSource("=ISLOGICAL(\"TRUE\")");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

TEST(BuiltinsIsLogical, ErrorIsFalseNotPropagated) {
  const Value v = EvalSource("=ISLOGICAL(#DIV/0!)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

TEST(BuiltinsIsLogical, BlankInputIsFalse) {
  const Value v = CallSingle("ISLOGICAL", Value::blank());
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

// ---------------------------------------------------------------------------
// ISERROR
// ---------------------------------------------------------------------------

TEST(BuiltinsIsError, Div0IsTrue) {
  const Value v = EvalSource("=ISERROR(#DIV/0!)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(BuiltinsIsError, NaIsTrue) {
  // ISERROR catches everything including #N/A; ISERR (next group) does not.
  const Value v = EvalSource("=ISERROR(#N/A)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(BuiltinsIsError, RefIsTrue) {
  const Value v = EvalSource("=ISERROR(#REF!)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(BuiltinsIsError, ValueIsTrue) {
  const Value v = EvalSource("=ISERROR(#VALUE!)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(BuiltinsIsError, ComputedDivZeroIsTrue) {
  // Confirms the dispatcher hands the materialised error to the body
  // rather than short-circuiting it (the smoking-gun for the
  // `propagate_errors = false` wiring on a non-literal trigger).
  const Value v = EvalSource("=ISERROR(1/0)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(BuiltinsIsError, NumberIsFalse) {
  const Value v = EvalSource("=ISERROR(1)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

TEST(BuiltinsIsError, TextIsFalse) {
  const Value v = EvalSource("=ISERROR(\"oops\")");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

TEST(BuiltinsIsError, BoolIsFalse) {
  const Value v = EvalSource("=ISERROR(TRUE)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

// ---------------------------------------------------------------------------
// ISERR (error EXCEPT #N/A)
// ---------------------------------------------------------------------------

TEST(BuiltinsIsErr, Div0IsTrue) {
  const Value v = EvalSource("=ISERR(#DIV/0!)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(BuiltinsIsErr, RefIsTrue) {
  const Value v = EvalSource("=ISERR(#REF!)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(BuiltinsIsErr, ValueIsTrue) {
  const Value v = EvalSource("=ISERR(#VALUE!)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(BuiltinsIsErr, NameIsTrue) {
  const Value v = EvalSource("=ISERR(#NAME?)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(BuiltinsIsErr, NumIsTrue) {
  const Value v = EvalSource("=ISERR(#NUM!)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(BuiltinsIsErr, NaIsFalse) {
  // The defining quirk: ISERR(#N/A) is FALSE.
  const Value v = EvalSource("=ISERR(#N/A)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

TEST(BuiltinsIsErr, NumberIsFalse) {
  const Value v = EvalSource("=ISERR(42)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

TEST(BuiltinsIsErr, TextIsFalse) {
  const Value v = EvalSource("=ISERR(\"x\")");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

// ---------------------------------------------------------------------------
// ISNA (only #N/A)
// ---------------------------------------------------------------------------

TEST(BuiltinsIsNa, NaIsTrue) {
  const Value v = EvalSource("=ISNA(#N/A)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(BuiltinsIsNa, Div0IsFalse) {
  const Value v = EvalSource("=ISNA(#DIV/0!)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

TEST(BuiltinsIsNa, RefIsFalse) {
  const Value v = EvalSource("=ISNA(#REF!)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

TEST(BuiltinsIsNa, ValueIsFalse) {
  const Value v = EvalSource("=ISNA(#VALUE!)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

TEST(BuiltinsIsNa, NumberIsFalse) {
  const Value v = EvalSource("=ISNA(0)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

TEST(BuiltinsIsNa, TextIsFalse) {
  const Value v = EvalSource("=ISNA(\"#N/A\")");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

// ---------------------------------------------------------------------------
// N (numeric coercion; never parses text)
// ---------------------------------------------------------------------------

TEST(BuiltinsN, NumberPassesThrough) {
  const Value v = EvalSource("=N(42)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 42.0);
}

TEST(BuiltinsN, NegativeFractionPassesThrough) {
  const Value v = EvalSource("=N(-3.5)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), -3.5);
}

TEST(BuiltinsN, TrueIsOne) {
  const Value v = EvalSource("=N(TRUE)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1.0);
}

TEST(BuiltinsN, FalseIsZero) {
  const Value v = EvalSource("=N(FALSE)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(BuiltinsN, AnyTextIsZero) {
  const Value v = EvalSource("=N(\"hello\")");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(BuiltinsN, NumericTextIsZeroNotParsed) {
  // CRITICAL: N never parses text. Contrast with VALUE, which does. This
  // is the divergence from the more permissive `coerce_to_number` path.
  const Value v = EvalSource("=N(\"123\")");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(BuiltinsN, EmptyTextIsZero) {
  const Value v = EvalSource("=N(\"\")");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

// An uncalled lambda is #VALUE!; a called one gives its result. Capture: lambda_text n_lambda, n_lambda_call.
TEST(BuiltinsN, LambdaIsValueError) {
  const Value v = EvalSource("=N(LAMBDA(x,x))");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
  const Value called = EvalSource("=N(LAMBDA(x,x)(5))");
  ASSERT_TRUE(called.is_number());
  EXPECT_EQ(called.as_number(), 5.0);
}

TEST(BuiltinsN, BlankIsZero) {
  Workbook wb = Workbook::create();
  const Value v = EvalSourceIn("=N(A1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(BuiltinsN, ReferenceReadsItsFirstCell) {
  Workbook wb = Workbook::create();
  Sheet& s = wb.sheet(0);
  s.set_cell_value(0U, 0U, Value::boolean(true));
  s.set_cell_value(1U, 0U, Value::number(2.0));
  s.set_cell_value(0U, 1U, Value::number(3.0));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Rng", "Sheet1!$A$2:$B$3")));
  const struct {
    const char* src;
    double expected;
  } cases[] = {{"=N(A1:A3)", 1.0}, {"=N(A1:B2)", 1.0},       {"=N(A2:A3)", 2.0},
               {"=N(Rng)", 2.0},   {"=N(A1:B2 B1:B2)", 3.0}, {"=N(OFFSET(A1,1,0,2,1))", 2.0},
               {"=N(C1:C3)", 0.0}};
  for (const auto& c : cases) {
    const Value v = EvalSourceIn(c.src, wb, s);
    ASSERT_TRUE(v.is_number()) << c.src << " " << v.debug_to_string();
    EXPECT_EQ(v.as_number(), c.expected) << c.src;
  }
}

TEST(BuiltinsN, ArrayIsCoercedElementByElement) {
  const Value v = EvalSource("=N({1,TRUE,\"a\"})");
  ASSERT_TRUE(v.is_array()) << v.debug_to_string();
  ASSERT_EQ(v.as_array_cols(), 3U);
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 1.0);
  EXPECT_EQ(v.as_array_cells()[1].as_number(), 1.0);
  EXPECT_EQ(v.as_array_cells()[2].as_number(), 0.0);
}

TEST(BuiltinsN, ErrorPropagates) {
  const Value v = EvalSource("=N(#DIV/0!)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(BuiltinsN, NaPropagates) {
  const Value v = EvalSource("=N(#N/A)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

TEST(BuiltinsN, ZeroArgsIsArityViolation) {
  const Value v = EvalSource("=N()");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

// ---------------------------------------------------------------------------
// T (text coercion; non-text becomes "")
// ---------------------------------------------------------------------------

TEST(BuiltinsT, TextPassesThrough) {
  const Value v = EvalSource("=T(\"hello\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "hello");
}

TEST(BuiltinsT, EmptyTextPassesThrough) {
  const Value v = EvalSource("=T(\"\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "");
}

TEST(BuiltinsT, NumberBecomesEmptyText) {
  const Value v = EvalSource("=T(42)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "");
}

TEST(BuiltinsT, ZeroBecomesEmptyText) {
  // Important corner: T(0) is "", NOT "0". T does not stringify numbers.
  const Value v = EvalSource("=T(0)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "");
}

TEST(BuiltinsT, BoolBecomesEmptyText) {
  const Value v = EvalSource("=T(TRUE)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "");
}

TEST(BuiltinsT, LambdaIsValueError) {
  const Value v = EvalSource("=T(LAMBDA(x,x))");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsT, BlankBecomesEmptyText) {
  Workbook wb = Workbook::create();
  const Value v = EvalSourceIn("=T(A1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "");
}

TEST(BuiltinsT, ReferenceReadsItsFirstCell) {
  Workbook wb = Workbook::create();
  Sheet& s = wb.sheet(0);
  s.set_cell_value(0U, 0U, Value::text("x"));
  s.set_cell_value(1U, 0U, Value::text("y"));
  s.set_cell_value(2U, 0U, Value::text("z"));
  s.set_cell_value(0U, 1U, Value::number(1.0));
  s.set_cell_value(1U, 1U, Value::number(2.0));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Rng", "Sheet1!$A$2:$B$3")));
  const struct {
    const char* src;
    const char* expected;
  } cases[] = {{"=T(A1:A3)", "x"},        {"=T(B1:B3)", ""},        {"=T(A2:A3)", "y"},
               {"=T(Rng)", "y"},          {"=T(A1:B2 A2:B3)", "y"}, {"=T(OFFSET(A1,2,0,2,1))", "z"},
               {"=T(A1:A3)&\"!\"", "x!"}, {"=T(C1:C3)", ""}};
  for (const auto& c : cases) {
    const Value v = EvalSourceIn(c.src, wb, s);
    ASSERT_TRUE(v.is_text()) << c.src << " " << v.debug_to_string();
    EXPECT_EQ(v.as_text(), c.expected) << c.src;
  }
}

TEST(BuiltinsT, ArrayIsCoercedElementByElement) {
  const Value v = EvalSource("=T({\"a\",1,TRUE})");
  ASSERT_TRUE(v.is_array()) << v.debug_to_string();
  ASSERT_EQ(v.as_array_cols(), 3U);
  EXPECT_EQ(v.as_array_cells()[0].as_text(), "a");
  EXPECT_EQ(v.as_array_cells()[1].as_text(), "");
  EXPECT_EQ(v.as_array_cells()[2].as_text(), "");
}

TEST(BuiltinsT, ErrorPropagates) {
  const Value v = EvalSource("=T(#DIV/0!)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(BuiltinsT, NaPropagates) {
  const Value v = EvalSource("=T(#N/A)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

TEST(BuiltinsT, ZeroArgsIsArityViolation) {
  const Value v = EvalSource("=T()");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsT, TwoArgsIsArityViolation) {
  const Value v = EvalSource("=T(\"a\", \"b\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

// ---------------------------------------------------------------------------
// ISEVEN (truncate-then-test; coerces through `coerce_to_number`)
// ---------------------------------------------------------------------------

TEST(BuiltinsIsEven, EvenIntegerIsTrue) {
  const Value v = EvalSource("=ISEVEN(4)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(BuiltinsIsEven, OddIntegerIsFalse) {
  const Value v = EvalSource("=ISEVEN(3)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

TEST(BuiltinsIsEven, ZeroIsTrue) {
  const Value v = EvalSource("=ISEVEN(0)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(BuiltinsIsEven, NegativeFractionTruncatesTowardZero) {
  // -2.9 truncates to -2 (NOT rounds to -3); -2 is even.
  const Value v = EvalSource("=ISEVEN(-2.9)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(BuiltinsIsEven, PositiveFractionTruncatesTowardZero) {
  // 3.9 truncates to 3 -> odd -> FALSE.
  const Value v = EvalSource("=ISEVEN(3.9)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

TEST(BuiltinsIsEven, TrueIsValueError) {
  // Mac Excel 365 rejects Bool inputs to ISEVEN/ISODD outright — TRUE is
  // NOT coerced to 1 the way it is in most numeric contexts.
  const Value v = EvalSource("=ISEVEN(TRUE)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsIsEven, FalseIsValueError) {
  // FALSE is also rejected, even though 0 would trivially be even.
  const Value v = EvalSource("=ISEVEN(FALSE)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsIsEven, BlankCoercesToZeroEven) {
  const Value v = CallSingle("ISEVEN", Value::blank());
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(BuiltinsIsEven, TextIsValueError) {
  const Value v = EvalSource("=ISEVEN(\"abc\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsIsEven, ErrorPropagates) {
  // Errors propagate through the dispatcher's default short-circuit;
  // ISEVEN does NOT clear `propagate_errors`.
  const Value v = EvalSource("=ISEVEN(#DIV/0!)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(BuiltinsIsEven, LargeFiniteIntegerDoesNotNarrowToInt64) {
  const Value v = EvalSource("=ISEVEN(1E20)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

// ---------------------------------------------------------------------------
// ISODD (analogue of ISEVEN)
// ---------------------------------------------------------------------------

TEST(BuiltinsIsOdd, OddIntegerIsTrue) {
  const Value v = EvalSource("=ISODD(3)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(BuiltinsIsOdd, EvenIntegerIsFalse) {
  const Value v = EvalSource("=ISODD(4)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

TEST(BuiltinsIsOdd, NegativeOddTruncates) {
  // -3.9 truncates to -3 -> odd -> TRUE.
  const Value v = EvalSource("=ISODD(-3.9)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(BuiltinsIsOdd, TrueIsValueError) {
  // Matches ISEVEN: Bool inputs are rejected, not coerced.
  const Value v = EvalSource("=ISODD(TRUE)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsIsOdd, ErrorPropagates) {
  const Value v = EvalSource("=ISODD(#NAME?)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Name);
}

TEST(BuiltinsIsOdd, LargeFiniteIntegerDoesNotNarrowToInt64) {
  const Value v = EvalSource("=ISODD(1E20)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

// ---------------------------------------------------------------------------
// ISNONTEXT (inverse of ISTEXT; error does NOT propagate)
// ---------------------------------------------------------------------------

TEST(BuiltinsIsNonText, TextIsFalse) {
  const Value v = EvalSource("=ISNONTEXT(\"hello\")");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

TEST(BuiltinsIsNonText, EmptyTextIsFalse) {
  const Value v = EvalSource("=ISNONTEXT(\"\")");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_FALSE(v.as_boolean());
}

TEST(BuiltinsIsNonText, NumberIsTrue) {
  const Value v = EvalSource("=ISNONTEXT(42)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(BuiltinsIsNonText, BoolIsTrue) {
  const Value v = EvalSource("=ISNONTEXT(TRUE)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(BuiltinsIsNonText, ErrorIsTrueNotPropagated) {
  // Smoking-gun test: ISNONTEXT(#DIV/0!) = TRUE (does NOT short-circuit
  // to the error). Matches ISERROR's pattern.
  const Value v = EvalSource("=ISNONTEXT(#DIV/0!)");
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(BuiltinsIsNonText, BlankIsTrue) {
  const Value v = CallSingle("ISNONTEXT", Value::blank());
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

// ---------------------------------------------------------------------------
// ERROR.TYPE
// ---------------------------------------------------------------------------

TEST(BuiltinsErrorType, DivZeroIsTwo) {
  const Value v = EvalSource("=ERROR.TYPE(#DIV/0!)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsErrorType, ValueIsThree) {
  const Value v = EvalSource("=ERROR.TYPE(#VALUE!)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 3.0);
}

TEST(BuiltinsErrorType, RefIsFour) {
  const Value v = EvalSource("=ERROR.TYPE(#REF!)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 4.0);
}

TEST(BuiltinsErrorType, NameIsFive) {
  const Value v = EvalSource("=ERROR.TYPE(#NAME?)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 5.0);
}

TEST(BuiltinsErrorType, NumIsSix) {
  const Value v = EvalSource("=ERROR.TYPE(#NUM!)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 6.0);
}

TEST(BuiltinsErrorType, NaIsSeven) {
  const Value v = EvalSource("=ERROR.TYPE(#N/A)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 7.0);
}

TEST(BuiltinsErrorType, ComputedErrorIsNotShortCircuited) {
  // Confirms propagate_errors=false wiring on a non-literal trigger: the
  // dispatcher must hand the materialised #DIV/0! to the body, not
  // short-circuit the call.
  const Value v = EvalSource("=ERROR.TYPE(1/0)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsErrorType, NumberIsNa) {
  // Non-error arg -> #N/A per Microsoft docs.
  const Value v = EvalSource("=ERROR.TYPE(42)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

TEST(BuiltinsErrorType, TextIsNa) {
  const Value v = EvalSource("=ERROR.TYPE(\"hello\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::NA);
}

// Mac Excel 365: a blocked spill gives 9, FIELDVALUE(1,"a") 13, FILTER({1},FALSE) 14.
TEST(BuiltinsErrorType, DynamicArrayAndDataTypeErrorsHaveCodes) {
  const struct {
    const char* src;
    double code;
  } cases[] = {{"=ERROR.TYPE(#SPILL!)", 9.0}, {"=ERROR.TYPE(#FIELD!)", 13.0}, {"=ERROR.TYPE(#CALC!)", 14.0}};
  for (const auto& c : cases) {
    SCOPED_TRACE(c.src);
    const Value v = EvalSource(c.src);
    ASSERT_TRUE(v.is_number());
    EXPECT_EQ(v.as_number(), c.code);
  }
}

TEST(BuiltinsErrorType, FilterWithNoMatchIsFourteen) {
  const Value v = EvalSource("=ERROR.TYPE(FILTER({1},FALSE))");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 14.0);
}

// ---------------------------------------------------------------------------
// TYPE
// ---------------------------------------------------------------------------

TEST(BuiltinsType, NumberIsOne) {
  const Value v = EvalSource("=TYPE(42)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1.0);
}

TEST(BuiltinsType, TextIsTwo) {
  const Value v = EvalSource("=TYPE(\"hello\")");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(BuiltinsType, BoolIsFour) {
  const Value v = EvalSource("=TYPE(TRUE)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 4.0);
}

TEST(BuiltinsType, ErrorIsSixteenNotPropagated) {
  // propagate_errors=false: TYPE(#DIV/0!) = 16, not #DIV/0!.
  const Value v = EvalSource("=TYPE(#DIV/0!)");
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 16.0);
}

TEST(BuiltinsType, BlankIsOne) {
  // Excel's documented behaviour: TYPE of an empty cell is 1 (Number).
  Workbook wb = Workbook::create();
  const Value v = EvalSourceIn("=TYPE(A1)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1.0);
}

TEST(BuiltinsType, ArrayIsSixtyFourAsAWhole) {
  for (const char* src : {"=TYPE({1,2;3,4})", "=TYPE(SEQUENCE(3))", "=TYPE({1})", "=TYPE({1,2}+1)"}) {
    const Value v = EvalSource(src);
    ASSERT_TRUE(v.is_number()) << src << " " << v.debug_to_string();
    EXPECT_EQ(v.as_number(), 64.0) << src;
  }
}

// ISEVEN / ISODD follow the Analysis-ToolPak rule: a boolean is #VALUE!.
TEST(BuiltinsInfoAnalysisToolPak, IsEvenBoolIsValue) {
  const Value v = EvalSource("=ISEVEN(TRUE)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsInfoAnalysisToolPak, IsOddBoolIsValue) {
  const Value v = EvalSource("=ISODD(FALSE)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

// `S1:S2!name` ranges the name `S1` with the qualified name `S2!name`; it is a reference only when both resolve.
TEST(BuiltinsIsRef, RangeOverNamesIsAReferenceOnlyWhenTheNamesResolve) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("nm", "Sheet1!$A$1")));
  const struct {
    const char* src;
    bool expected;
  } cases[] = {
      // `=ISREF(Sheet1:Sheet2!nm)` is FALSE: the left name `Sheet1` is undefined.
      {"=ISREF(Sheet1:Sheet2!nm)", false},
      // `ISREF(A1:nm)` is TRUE.
      {"=ISREF(A1:nm)", true},
  };
  for (const auto& c : cases) {
    const Value v = EvalSourceIn(c.src, wb, wb.sheet(0));
    ASSERT_TRUE(v.is_boolean()) << c.src << " " << v.debug_to_string();
    EXPECT_EQ(v.as_boolean(), c.expected) << c.src;
  }
  // `ISREF(Sheet1:Sheet2!nm)` with a defined name `Sheet1` = Sheet1!$B$5 is TRUE.
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Sheet1", "Sheet1!$B$5")));
  const Value v = EvalSourceIn("=ISREF(Sheet1:Sheet2!nm)", wb, wb.sheet(0));
  ASSERT_TRUE(v.is_boolean()) << v.debug_to_string();
  EXPECT_TRUE(v.as_boolean());
}

}  // namespace
}  // namespace eval
}  // namespace formulon
