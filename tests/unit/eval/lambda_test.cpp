//
// Evaluator tests for the `LAMBDA` form (`parser::NodeKind::Lambda`) and
// immediately-invoked lambda call (`parser::NodeKind::LambdaCall`).
//
// Two layers of coverage:
//
//   * AST-driven (lower layer): tests that build the AST directly via the
//     `make_lambda` / `make_lambda_call` factories. These pin down the
//     evaluator surface independently of the parser front-end.
//
//   * Parser-driven (upper layer): tests that go through `Parser::Parse` so
//     that end-user formula source like `=LAMBDA(x, x*2)(5)` exercises the
//     full pipeline. These also cover the name-bound dispatch path where a
//     `LET`-bound LAMBDA is invoked through an ordinary `f(x)` Call AST
//     node (no `LambdaCall` node ever materialises).
//
// Coverage (AST layer):
//   * IIFE (immediately-invoked function expression).
//   * Multi-param IIFE.
//   * Zero-param IIFE.
//   * `LET`-bound lambda dispatched through a `NameRef` callee.
//   * Closure capture: lambda body sees an outer `LET` binding.
//   * Nested lambdas / currying.
//   * Arity mismatch -> #VALUE!.
//   * Argument-error propagation.
//   * Non-lambda callee -> #VALUE!.
//   * Top-level `Lambda` value surface contract: `evaluate()` projects it
//     onto `#CALC!` to match Mac Excel 365's cell renderer.
//
// Coverage (parser layer):
//   * IIFE / multi-param / zero-param / LET-dispatch / closure capture /
//     currying — all expressed as formula source.
//   * Arity-mismatch and argument-error paths.
//   * Parser-level rejection of empty LAMBDA, cell-ref-shaped param,
//     duplicate param names.
//   * Calling a non-lambda LET binding via `name(args)` -> #VALUE!.
//   * Reference arguments bind as references, in calls and helper callbacks.

#include <cstdint>
#include <iterator>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "eval/eval_context.h"
#include "eval/function_registry.h"
#include "eval/lambda_value.h"
#include "eval/tree_walker.h"
#include "gtest/gtest.h"
#include "parser/ast.h"
#include "parser/parser.h"
#include "sheet.h"
#include "sheet_metadata.h"
#include "test_eval_helpers.h"
#include "util/test_eval_helpers.h"
#include "utils/arena.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

using parser::AstNode;
using parser::BinOp;
using parser::make_binary_op;
using parser::make_lambda;
using parser::make_lambda_call;
using parser::make_let_binding;
using parser::make_literal;
using parser::make_name_ref;

// Convenience: small wrapper that owns an arena and the ad-hoc AST built for
// each test, so tests stay focused on the assertions.
struct AstBuilder {
  Arena arena;

  AstNode* num(double v) { return make_literal(arena, Value::number(v)); }
  AstNode* nameref(std::string_view name) { return make_name_ref(arena, name); }
  AstNode* mul(AstNode* a, AstNode* b) { return make_binary_op(arena, BinOp::Mul, a, b); }
  AstNode* add(AstNode* a, AstNode* b) { return make_binary_op(arena, BinOp::Add, a, b); }
  AstNode* div(AstNode* a, AstNode* b) { return make_binary_op(arena, BinOp::Div, a, b); }

  AstNode* lambda1(std::string_view p0, AstNode* body) {
    std::vector<std::string_view> params{p0};
    return make_lambda(arena, params.data(), 1, /*optional_count=*/0, body);
  }
  AstNode* lambda2(std::string_view p0, std::string_view p1, AstNode* body) {
    std::vector<std::string_view> params{p0, p1};
    return make_lambda(arena, params.data(), 2, /*optional_count=*/0, body);
  }
  AstNode* lambda0(AstNode* body) { return make_lambda(arena, /*params=*/nullptr, 0, /*optional_count=*/0, body); }

  AstNode* call(AstNode* callee, std::vector<AstNode*> args) {
    std::vector<const AstNode*> as;
    as.reserve(args.size());
    for (AstNode* a : args) {
      as.push_back(a);
    }
    return make_lambda_call(arena, callee, as.empty() ? nullptr : as.data(), static_cast<std::uint32_t>(as.size()));
  }
};

Value Eval(AstBuilder& b, AstNode* root) {
  return evaluate(*root, b.arena, default_registry(), test::mac_context());
}

// ---------------------------------------------------------------------------
// IIFE shapes
// ---------------------------------------------------------------------------

TEST(EvalLambda, SingleParamIIFE) {
  // =LAMBDA(x, x*2)(5) -> 10
  AstBuilder b;
  AstNode* body = b.mul(b.nameref("x"), b.num(2.0));
  AstNode* lam = b.lambda1("x", body);
  AstNode* call = b.call(lam, {b.num(5.0)});
  const Value v = Eval(b, call);
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 10.0);
}

TEST(EvalLambda, MultiParamIIFE) {
  // =LAMBDA(x, y, x+y)(3, 4) -> 7
  AstBuilder b;
  AstNode* body = b.add(b.nameref("x"), b.nameref("y"));
  AstNode* lam = b.lambda2("x", "y", body);
  AstNode* call = b.call(lam, {b.num(3.0), b.num(4.0)});
  const Value v = Eval(b, call);
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 7.0);
}

TEST(EvalLambda, ZeroParamIIFE) {
  // =LAMBDA(42)() -> 42 (the body is the constant 42; no params).
  AstBuilder b;
  AstNode* body = b.num(42.0);
  AstNode* lam = b.lambda0(body);
  AstNode* call = b.call(lam, {});
  const Value v = Eval(b, call);
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 42.0);
}

// ---------------------------------------------------------------------------
// LET-bound dispatch
// ---------------------------------------------------------------------------

TEST(EvalLambda, LetBoundLambdaDispatch) {
  // =LET(f, LAMBDA(x, x*2), f(5) + f(10)) -> 30.
  AstBuilder b;
  AstNode* body = b.mul(b.nameref("x"), b.num(2.0));
  AstNode* lam = b.lambda1("x", body);

  // f(5) + f(10)
  AstNode* call_a = b.call(b.nameref("f"), {b.num(5.0)});
  AstNode* call_b = b.call(b.nameref("f"), {b.num(10.0)});
  AstNode* sum = b.add(call_a, call_b);

  std::vector<std::string_view> names{"f"};
  std::vector<const AstNode*> exprs{lam};
  AstNode* let = make_let_binding(b.arena, names.data(), exprs.data(), 1, sum);

  const Value v = Eval(b, let);
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 30.0);
}

TEST(EvalLambda, ClosureCapturesLetBinding) {
  // =LET(y, 100, LAMBDA(x, x+y))(5) -> 105.
  AstBuilder b;
  AstNode* body = b.add(b.nameref("x"), b.nameref("y"));
  AstNode* lam = b.lambda1("x", body);

  std::vector<std::string_view> names{"y"};
  std::vector<const AstNode*> exprs{b.num(100.0)};
  AstNode* let = make_let_binding(b.arena, names.data(), exprs.data(), 1, lam);

  // Apply the LET-result lambda to 5 at the outermost level.
  AstNode* call = b.call(let, {b.num(5.0)});
  const Value v = Eval(b, call);
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 105.0);
}

TEST(EvalLambda, NestedLambdaCurrying) {
  // =LAMBDA(x, LAMBDA(y, x+y))(3)(4) -> 7.
  AstBuilder b;
  AstNode* inner_body = b.add(b.nameref("x"), b.nameref("y"));
  AstNode* inner = b.lambda1("y", inner_body);
  AstNode* outer = b.lambda1("x", inner);
  AstNode* call_outer = b.call(outer, {b.num(3.0)});
  AstNode* call_inner = b.call(call_outer, {b.num(4.0)});
  const Value v = Eval(b, call_inner);
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 7.0);
}

// ---------------------------------------------------------------------------
// Error paths
// ---------------------------------------------------------------------------

TEST(EvalLambda, ArityMismatchSurfacesValueError) {
  // =LAMBDA(x, y, x+y)(1) -> #VALUE!
  AstBuilder b;
  AstNode* body = b.add(b.nameref("x"), b.nameref("y"));
  AstNode* lam = b.lambda2("x", "y", body);
  AstNode* call = b.call(lam, {b.num(1.0)});
  const Value v = Eval(b, call);
  ASSERT_TRUE(v.is_error()) << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(EvalLambda, ArgumentErrorPropagates) {
  // =LAMBDA(x, x+1)(1/0) -> #DIV/0!
  AstBuilder b;
  AstNode* body = b.add(b.nameref("x"), b.num(1.0));
  AstNode* lam = b.lambda1("x", body);
  AstNode* div_by_zero = b.div(b.num(1.0), b.num(0.0));
  AstNode* call = b.call(lam, {div_by_zero});
  const Value v = Eval(b, call);
  ASSERT_TRUE(v.is_error()) << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(EvalLambda, NonLambdaCalleeSurfacesValueError) {
  // The parser does not currently emit `LambdaCall` nodes from source, but
  // the evaluator must still reject a non-lambda callee defensively when
  // future parser changes admit such forms. Build the AST directly.
  // Calls a literal number — i.e. `(42)(7)` — which must yield #VALUE!.
  AstBuilder b;
  AstNode* call = b.call(b.num(42.0), {b.num(7.0)});
  const Value v = Eval(b, call);
  ASSERT_TRUE(v.is_error()) << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

// ---------------------------------------------------------------------------
// Top-level surface contract
// ---------------------------------------------------------------------------

TEST(EvalLambda, BareLambdaAtTopLevelYieldsCalcError) {
  // Mac Excel 365 displays a non-IIFE LAMBDA expression in a cell as
  // `#CALC!` because the renderer cannot project a closure onto a scalar.
  // The internal evaluator still produces Lambda values for IIFE / LET
  // dispatch — only the public `evaluate()` boundary projects onto #CALC!.
  AstBuilder b;
  AstNode* body = b.add(b.nameref("x"), b.num(1.0));
  AstNode* lam = b.lambda1("x", body);
  const Value v = Eval(b, lam);
  ASSERT_TRUE(v.is_error()) << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::Calc);
}

TEST(EvalLambda, DebugStringShowsParamCount) {
  // The internal Lambda value is observable via `debug_to_string` for
  // diagnostics. Build a Lambda value through the IIFE-less path that
  // does NOT go through `evaluate()` (which would project onto #CALC!),
  // by using `eval_node` directly via a closure-capture round-trip.
  // Simpler: construct a LambdaValue manually and verify the renderer.
  Arena arena;
  auto* lv = arena.create<LambdaValue>();
  ASSERT_NE(lv, nullptr);
  lv->params = nullptr;
  lv->param_count = 3;
  lv->optional_count = 0;
  lv->body = nullptr;  // Not dereferenced by debug_to_string.
  lv->captured_env = nullptr;
  const Value v = Value::lambda(lv);
  EXPECT_EQ(v.debug_to_string(), "Lambda(3 params)");
}

// ---------------------------------------------------------------------------
// Parser-driven tests
// ---------------------------------------------------------------------------
//
// These build the AST through `Parser::Parse` so that end-user formula
// source exercises the full LAMBDA / IIFE pipeline (parameter parsing,
// postfix `(` for IIFE / curry, name-bound dispatch via NameEnv).

// Owns the parse and eval arenas plus the parser so caller assertions can
// inspect the produced diagnostics. Re-creating the parser per test is
// cheap and keeps each case fully isolated.
struct ParseAndEval {
  Arena parse_arena;
  Arena eval_arena;
  parser::Parser p;
  parser::AstNode* root = nullptr;

  explicit ParseAndEval(std::string_view src) : p(src, parse_arena) { root = p.parse(); }

  Value run() {
    if (root == nullptr) {
      return Value::error(ErrorCode::Name);
    }
    return evaluate(*root, eval_arena, default_registry(), test::mac_context());
  }
};

// Convenience wrapper for the common "parse, expect no errors, evaluate"
// flow. Tests that assert parse diagnostics use `ParseAndEval` directly.
Value EvalSource(std::string_view src) {
  ParseAndEval pe(src);
  EXPECT_TRUE(pe.p.errors().empty()) << "unexpected parse errors for: " << src;
  return pe.run();
}

TEST(EvalLambda, ParserSingleParamIIFE) {
  // =LAMBDA(x, x*2)(5) -> 10.
  const Value v = EvalSource("=LAMBDA(x, x*2)(5)");
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 10.0);
}

TEST(EvalLambda, ParserMultiParamIIFE) {
  // =LAMBDA(x, y, x+y)(3, 4) -> 7.
  const Value v = EvalSource("=LAMBDA(x, y, x+y)(3, 4)");
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 7.0);
}

TEST(EvalLambda, ParserZeroParamIIFE) {
  // =LAMBDA(42)() -> 42 (single slot is body; zero parameters).
  const Value v = EvalSource("=LAMBDA(42)()");
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 42.0);
}

TEST(EvalLambda, ParserLetBoundLambdaDispatch) {
  // =LET(f, LAMBDA(x, x*2), f(5)+f(10)) -> 30.
  // The parser produces a `Call` node for `f(...)`; the evaluator's
  // name-bound dispatch path resolves `f` to the Lambda value and
  // invokes it as if the user had written an explicit IIFE.
  const Value v = EvalSource("=LET(f, LAMBDA(x, x*2), f(5)+f(10))");
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 30.0);
}

TEST(EvalLambda, ParserClosureCapturesLetBinding) {
  // =LET(y, 100, LAMBDA(x, x+y)(5)) -> 105. The inner LAMBDA closes over
  // the LET-bound `y`; the IIFE applies it at the body site.
  const Value v = EvalSource("=LET(y, 100, LAMBDA(x, x+y)(5))");
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 105.0);
}

TEST(EvalLambda, ParserNestedLambdaCurryingFromSource) {
  // =LAMBDA(x, LAMBDA(y, x+y))(3)(4) -> 7. The postfix `(` rule chains
  // the second IIFE onto the first invocation's result.
  const Value v = EvalSource("=LAMBDA(x, LAMBDA(y, x+y))(3)(4)");
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 7.0);
}

TEST(EvalLambda, ParserArityMismatchSurfacesValueError) {
  // =LAMBDA(x, y, x+y)(1) -> #VALUE!.
  const Value v = EvalSource("=LAMBDA(x, y, x+y)(1)");
  ASSERT_TRUE(v.is_error()) << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(EvalLambda, ParserArgumentErrorCanBeCaughtInIifeBody) {
  // =LAMBDA(x, IFERROR(x, 99))(1/0) -> 99. Lambda arguments are values,
  // including errors: returning before binding x would make IFERROR unable to
  // observe it, unlike an equivalent LET binding.
  const Value v = EvalSource("=LAMBDA(x, IFERROR(x, 99))(1/0)");
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 99.0);
}

TEST(EvalLambda, ParserOptionalParamOmittedTakesGuardedBranch) {
  // =LAMBDA(x, [y], IF(ISOMITTED(y), x, x+y))(5) -> 5.
  // The optional `y` is omitted; ISOMITTED detects the omitted slot and
  // the IF picks the unguarded `x` branch.
  const Value v = EvalSource("=LAMBDA(x, [y], IF(ISOMITTED(y), x, x+y))(5)");
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 5.0);
}

TEST(EvalLambda, ParserOptionalParamSuppliedTakesPresentBranch) {
  // =LAMBDA(x, [y], IF(ISOMITTED(y), x, x+y))(5,10) -> 15.
  const Value v = EvalSource("=LAMBDA(x, [y], IF(ISOMITTED(y), x, x+y))(5,10)");
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 15.0);
}

TEST(EvalLambda, ParserOptionalParamMinArityStillEnforced) {
  // Required slots = `param_count - optional_count` = 1; calling with
  // zero args still surfaces #VALUE!.
  const Value v = EvalSource("=LAMBDA(x, [y], x)()");
  ASSERT_TRUE(v.is_error()) << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(EvalLambda, ParserIsomittedOnLiteralReturnsFalse) {
  // ISOMITTED outside any LAMBDA call (or applied to a non-name-ref
  // arg) returns FALSE.
  const Value v = EvalSource("=ISOMITTED(5)");
  ASSERT_TRUE(v.is_boolean()) << v.debug_to_string();
  EXPECT_FALSE(v.as_boolean());
}

TEST(EvalLambda, ParserIsomittedOnPresentLambdaParamReturnsFalse) {
  // =LET(f, LAMBDA(x, ISOMITTED(x)), f(5)) -> FALSE. `x` is a regular
  // (non-optional) param and is bound, so the omitted flag is FALSE.
  const Value v = EvalSource("=LET(f, LAMBDA(x, ISOMITTED(x)), f(5))");
  ASSERT_TRUE(v.is_boolean()) << v.debug_to_string();
  EXPECT_FALSE(v.as_boolean());
}

TEST(EvalLambda, ParserEmptyLambdaIsParseError) {
  // =LAMBDA() -> the parser must surface the dedicated `LambdaEmpty`
  // diagnostic; the evaluator surfaces `#NAME?` from the
  // `ErrorPlaceholder` left in the AST. The diagnostic is the
  // load-bearing assertion here.
  ParseAndEval pe("=LAMBDA()");
  ASSERT_FALSE(pe.p.errors().empty());
  bool saw = false;
  for (const auto& e : pe.p.errors()) {
    if (e.code == parser::ParseErrorCode::LambdaEmpty) {
      saw = true;
      break;
    }
  }
  EXPECT_TRUE(saw) << "expected LambdaEmpty diagnostic";
}

TEST(EvalLambda, ParserCellRefShapedParamIsParseError) {
  // =LAMBDA(A1, x) -> the param slot `A1` is forbidden because it
  // collides with the A1 cell reference. The tokenizer routes the
  // shape into `CellRef` which `parse_lambda_call` recognises and
  // diagnoses with `LambdaInvalidParam`.
  ParseAndEval pe("=LAMBDA(A1, x)");
  ASSERT_FALSE(pe.p.errors().empty());
  bool saw = false;
  for (const auto& e : pe.p.errors()) {
    if (e.code == parser::ParseErrorCode::LambdaInvalidParam) {
      saw = true;
      break;
    }
  }
  EXPECT_TRUE(saw) << "expected LambdaInvalidParam diagnostic";
}

TEST(EvalLambda, ParserDuplicateParamIsParseError) {
  // =LAMBDA(x, x, body) -> the second `x` shadows the first; the
  // parser rejects with `LambdaDuplicateParam`.
  ParseAndEval pe("=LAMBDA(x, x, body)");
  ASSERT_FALSE(pe.p.errors().empty());
  bool saw = false;
  for (const auto& e : pe.p.errors()) {
    if (e.code == parser::ParseErrorCode::LambdaDuplicateParam) {
      saw = true;
      break;
    }
  }
  EXPECT_TRUE(saw) << "expected LambdaDuplicateParam diagnostic";
}

TEST(EvalLambda, ParserArgErrorPropagatesThroughNameDispatch) {
  // =LET(f, LAMBDA(x, x+1), f(1/0)) -> #DIV/0!. Argument-evaluation
  // errors must propagate through the name-bound dispatch path, the
  // same way they do through an explicit IIFE.
  const Value v = EvalSource("=LET(f, LAMBDA(x, x+1), f(1/0))");
  ASSERT_TRUE(v.is_error()) << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(EvalLambda, ParserCallingNonLambdaBindingIsValueError) {
  // =LET(k, 5, k(1)) -> #VALUE!. The bound value is a number; calling
  // a non-callable resolves to #VALUE! at the dispatch site (matches
  // Excel's behaviour for the analogous `(1)(2)` IIFE shape).
  const Value v = EvalSource("=LET(k, 5, k(1))");
  ASSERT_TRUE(v.is_error()) << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

// ---------------------------------------------------------------------------
// Reference-bound parameters
// ---------------------------------------------------------------------------

// A1:A10 = 1..10, B1:B10 = 10..100.
Workbook ParamFixture() {
  Workbook wb = Workbook::create();
  for (std::uint32_t r = 0; r < 10; ++r) {
    const double n = static_cast<double>(r + 1U);
    wb.sheet(0).set_cell_value(r, 0, Value::number(n));
    wb.sheet(0).set_cell_value(r, 1, Value::number(n * 10.0));
  }
  return wb;
}

Value EvalParam(std::string_view src) {
  const Workbook wb = ParamFixture();
  return formulon::test::EvalSourceAt(src, wb, wb.sheet(0), 19, 7);
}

void ExpectParamBool(std::string_view src, bool expected) {
  const Value v = EvalParam(src);
  ASSERT_TRUE(v.is_boolean()) << src << " -> " << v.debug_to_string();
  EXPECT_EQ(v.as_boolean(), expected) << src;
}

void ExpectParamNumber(std::string_view src, double expected) {
  const Value v = EvalParam(src);
  ASSERT_TRUE(v.is_number()) << src << " -> " << v.debug_to_string();
  EXPECT_EQ(v.as_number(), expected) << src;
}

void ExpectParamText(std::string_view src, std::string_view expected) {
  const Value v = EvalParam(src);
  ASSERT_TRUE(v.is_text()) << src << " -> " << v.debug_to_string();
  EXPECT_EQ(v.as_text(), expected) << src;
}

TEST(EvalLambdaReferenceParam, ReferenceArgumentStaysReference) {
  ExpectParamBool("=LAMBDA(r,ISREF(r))(A1)", true);
  ExpectParamBool("=LAMBDA(r,ISREF(r))(A1:A3)", true);
  ExpectParamBool("=LAMBDA(r,ISREF(r))(OFFSET(A1,1,0))", true);
  ExpectParamBool("=LAMBDA(r,ISREF(r))(IF(TRUE,A1:A3,0))", true);
  ExpectParamBool("=LAMBDA(r,ISREF(r))(A1:A3 A2:A3)", true);
  ExpectParamNumber("=LAMBDA(r,ROWS(r))(A1:A3 A2:A3)", 2.0);
}

void ExpectParamError(std::string_view src, ErrorCode expected) {
  const Value v = EvalParam(src);
  ASSERT_TRUE(v.is_error()) << src << " -> " << v.debug_to_string();
  EXPECT_EQ(v.as_error(), expected) << src;
}

// An array callee is applied per element: every element is #VALUE!, the shape kept.
void ExpectParamValueGrid(std::string_view src, std::uint32_t rows, std::uint32_t cols) {
  const Value v = EvalParam(src);
  ASSERT_TRUE(v.is_array()) << src << " -> " << v.debug_to_string();
  ASSERT_EQ(v.as_array_rows(), rows) << src;
  ASSERT_EQ(v.as_array_cols(), cols) << src;
  for (std::uint32_t r = 0; r < rows; ++r) {
    for (std::uint32_t c = 0; c < cols; ++c) {
      const Value cell = v.as_array_cells()[r * cols + c];
      ASSERT_TRUE(cell.is_error()) << src;
      EXPECT_EQ(cell.as_error(), ErrorCode::Value) << src;
    }
  }
}

// Applying a value that is not a function, as Excel 16.118 answers it: the
// callee is judged before any argument is read.
TEST(EvalLambdaCallee, ReferenceByAnyRouteIsRef) {
  for (const char* src :
       {"=INDEX(A1:A3,1)(1)", "=OFFSET(A1,0,0)(1)", "=INDIRECT(\"A1\")(1)", "=IF(TRUE,A1)(1)",
        "=XLOOKUP(1,A1:A3,B1:B3)(1)", "=LET(r,A1,r(1))", "=IF(FALSE,1,INDEX(B:B,2)(1))", "=INDEX(B:B,99999999)(1)"}) {
    ExpectParamError(src, ErrorCode::Ref);
  }
}

TEST(EvalLambdaCallee, ScalarBooleanIsRef) {
  for (const char* src :
       {"=LET(b,TRUE,b(1))", "=LET(b,FALSE,b(1))", "=CHOOSE(1,TRUE)(1)", "=LET(b,1=1,b(1))", "=LET(b,A1=1,b(1))"}) {
    ExpectParamError(src, ErrorCode::Ref);
  }
}

TEST(EvalLambdaCallee, ErrorPropagatesBeforeTheArguments) {
  ExpectParamError("=LET(e,NA(),e(1))", ErrorCode::NA);
  ExpectParamError("=LET(e,NA(),e(1/0))", ErrorCode::NA);
}

TEST(EvalLambdaCallee, NumberAndTextAreValue) {
  ExpectParamError("=LET(k,5,k(1))", ErrorCode::Value);
  ExpectParamError("=LET(s,\"a\",s(1))", ErrorCode::Value);
}

TEST(EvalLambdaCallee, ArrayIsValuePerElement) {
  ExpectParamValueGrid("=LET(a,{1,2},a(1))", 1U, 2U);
  ExpectParamValueGrid("=LET(a,SEQUENCE(2),a(1))", 2U, 1U);
  ExpectParamValueGrid("=LET(a,{TRUE},a(1))", 1U, 1U);
}

TEST(EvalLambdaCallee, LambdaFromACallIsInvoked) {
  ExpectParamNumber("=CHOOSE(1,LAMBDA(x,x))(1)", 1.0);
  ExpectParamNumber("=IF(TRUE,LAMBDA(x,x))(1)", 1.0);
}

// A LET result is a callee like a call result (Excel 16.118).
TEST(EvalLambdaCallee, LetResultIsCalled) {
  ExpectParamNumber("=LET(f,LAMBDA(x,x+1),f)(1)", 2.0);
  ExpectParamError("=LET(x,A1,x)(1)", ErrorCode::Ref);
}

TEST(EvalLambdaReferenceParam, ValueArgumentIsNotReference) {
  ExpectParamBool("=LAMBDA(r,ISREF(r))(1)", false);
  ExpectParamBool("=LAMBDA(r,ISREF(r))(A1+0)", false);
  ExpectParamBool("=LAMBDA(r,ISREF(r))({1,2})", false);
  ExpectParamNumber("=LAMBDA(r,r*2)(A5)", 10.0);
}

TEST(EvalLambdaReferenceParam, PositionAndOffsetReadTheArgument) {
  ExpectParamNumber("=LAMBDA(r,ROW(r))(B5)", 5.0);
  ExpectParamNumber("=LAMBDA(r,COLUMN(r))(B2:B3)", 2.0);
  ExpectParamNumber("=LAMBDA(r,OFFSET(r,1,0))(A1)", 2.0);
  ExpectParamNumber("=LAMBDA(r,SUM(OFFSET(r,0,0,2,1)))(A1)", 3.0);
  ExpectParamText("=LAMBDA(r,CELL(\"address\",r))(B2)", "$B$2");
  ExpectParamNumber("=LAMBDA(r,SUM(r:A3))(A2)", 5.0);
  ExpectParamNumber("=LAMBDA(r,ROW(r))(INDEX(A1:A10,4))", 4.0);
}

TEST(EvalLambdaReferenceParam, ReferenceFlowsThroughNamesAndNesting) {
  ExpectParamNumber("=LAMBDA(r,LAMBDA(s,ROW(s))(r))(B5)", 5.0);
  ExpectParamNumber("=LET(f,LAMBDA(r,ROW(r)),f(B5))", 5.0);
  ExpectParamNumber("=LET(x,B5,LAMBDA(r,ROW(r))(x))", 5.0);
  ExpectParamNumber("=LET(f,LAMBDA(r,ROW(r)),LET(x,B7,f(x)))", 7.0);
}

// The argument resolves in the caller's scope, so a name the lambda body
// rebinds cannot move the reference the argument named.
TEST(EvalLambdaReferenceParam, ArgumentResolvesInCallerScope) {
  ExpectParamNumber("=LET(n,3,LAMBDA(n,r,ROW(r))(1,INDEX(A1:A10,n)))", 3.0);
  ExpectParamNumber("=LET(n,3,LAMBDA(n,r,ROW(r))(1,OFFSET(A1,n,0)))", 4.0);
}

TEST(EvalLambdaReferenceParam, HelperCallbacksReceiveReferences) {
  const Value map = EvalParam("=MAP(A1:A3,LAMBDA(x,CELL(\"address\",x)))");
  ASSERT_TRUE(map.is_array()) << map.debug_to_string();
  ASSERT_EQ(map.as_array()->rows, 3U);
  EXPECT_EQ(map.as_array()->cells[2].as_text(), "$A$3");
  const Value byrow = EvalParam("=BYROW(A2:B3,LAMBDA(x,ROW(x)*100+SUM(x)))");
  ASSERT_TRUE(byrow.is_array()) << byrow.debug_to_string();
  EXPECT_EQ(byrow.as_array()->cells[0].as_number(), 222.0);
  EXPECT_EQ(byrow.as_array()->cells[1].as_number(), 333.0);
  const Value bycol = EvalParam("=BYCOL(A1:B2,LAMBDA(x,COLUMN(x)))");
  ASSERT_TRUE(bycol.is_array()) << bycol.debug_to_string();
  EXPECT_EQ(bycol.as_array()->cells[1].as_number(), 2.0);
  ExpectParamText("=REDUCE(\"\",A1:A3,LAMBDA(a,v,a&ROW(v)))", "123");
  ExpectParamBool("=REDUCE(A1,A2:A2,LAMBDA(a,v,ISREF(a)))", true);
  ExpectParamBool("=REDUCE(A1,A2:A3,LAMBDA(a,v,ISREF(a)))", false);
  const Value scan = EvalParam("=SCAN(0,A4:A5,LAMBDA(a,v,ROW(v)))");
  ASSERT_TRUE(scan.is_array()) << scan.debug_to_string();
  EXPECT_EQ(scan.as_array()->cells[1].as_number(), 5.0);
}

TEST(EvalLambdaReferenceParam, HelperCallbacksOverArraysReceiveValues) {
  const Value map = EvalParam("=MAP({1,2},LAMBDA(x,ISREF(x)))");
  ASSERT_TRUE(map.is_array()) << map.debug_to_string();
  EXPECT_FALSE(map.as_array()->cells[0].as_boolean());
  const Value makearray = EvalParam("=MAKEARRAY(1,2,LAMBDA(r,c,ISREF(r)))");
  ASSERT_TRUE(makearray.is_array()) << makearray.debug_to_string();
  EXPECT_FALSE(makearray.as_array()->cells[1].as_boolean());
  const Value byrow = EvalParam("=BYROW({1,2;3,4},LAMBDA(x,SUM(x)))");
  ASSERT_TRUE(byrow.is_array()) << byrow.debug_to_string();
  EXPECT_EQ(byrow.as_array()->cells[1].as_number(), 7.0);
}

// Calling a cell is #REF! whatever it holds, and so is calling a name bound
// to a reference; a name bound to a value is #VALUE!.
TEST(EvalLambdaReferenceParam, CallingAReferenceIsRef) {
  ExpectParamError("=A1(1)", ErrorCode::Ref);
  ExpectParamError("=E1(1)", ErrorCode::Ref);
  ExpectParamError("=LAMBDA(f,f(1))(A1)", ErrorCode::Ref);
  ExpectParamError("=LAMBDA(f,f(1))(A1:A2)", ErrorCode::Ref);
  ExpectParamError("=LET(f,A1,f(1))", ErrorCode::Ref);
  ExpectParamError("=LAMBDA(f,f(1))(5)", ErrorCode::Value);
  ExpectParamError("=LET(f,5,f(1))", ErrorCode::Value);
}

// Every reference shape is #REF! as a callee.
TEST(EvalLambdaReferenceParam, CallingAReferenceShapeIsRef) {
  for (const char* src : {"=(A1)(1)", "=(A1:A2)(1)", "=LET(f,(A1,B1),f(1))", "=LET(f,A1:B2 B1:B3,f(1))", "=1:1(1)",
                          "=$1:$1(1)", "=B:B(1)", "=Sheet1!B:B(1)", "=$A$1:$B$2(1)", "=LE:NA(1)", "=LE:NA()",
                          "=A:ABS(1)", "=ABS:A(1)", "=NA:NA(1)", "=LOG:LOG(1)"}) {
    ExpectParamError(src, ErrorCode::Ref);
  }
}

// A bound name left of `:` ranges from its value: a number gives #VALUE!, an unknown name or call #NAME?; a bound
// right side keeps the column-pair callee.
TEST(EvalLambdaReferenceParam, BoundNameLeftOfColon) {
  for (const char* src : {"=LET(LE,5,LE:LE)", "=LET(LE,5,LE:LE(1))", "=LET(B,5,B:B)", "=LET(B,5,B:B(1))"}) {
    ExpectParamError(src, ErrorCode::Value);
  }
  for (const char* src : {"=LET(LE,5,LE:B)", "=LET(LE,5,LE:B(1))"}) {
    ExpectParamError(src, ErrorCode::Name);
  }
  for (const char* src : {"=LET(LE,5,NA:LE())", "=LET(LE,5,B:LE(1))", "=LET(x,5,LE:NA())"}) {
    ExpectParamError(src, ErrorCode::Ref);
  }
}

// `:`, union and intersection answer the first error operand, left to right, before a
// non-reference operand's #VALUE!.
TEST(EvalLambdaReferenceParam, ReferenceOperatorsAnswerTheFirstErrorOperand) {
  struct Row {
    const char* x;
    const char* y;
    ErrorCode want;
  };
  const Row rows[] = {
      {"5", "NA()", ErrorCode::NA},   {"NA()", "5", ErrorCode::NA},  {"1/0", "NA()", ErrorCode::Div0},
      {"NA()", "1/0", ErrorCode::NA}, {"A1", "NA()", ErrorCode::NA}, {"NA()", "A1", ErrorCode::NA},
      {"5", "A1", ErrorCode::Value},  {"A1", "5", ErrorCode::Value}, {"5", "5", ErrorCode::Value},
      {"5", "", ErrorCode::Name},     {"", "5", ErrorCode::Name},    {"A1", "", ErrorCode::Name},
      {"", "A1", ErrorCode::Name},    {"NA()", "", ErrorCode::NA},   {"", "NA()", ErrorCode::Name},
  };
  // An empty operand is the undefined name `qqzzundef`, spelled in place; the rest are LET-bound.
  for (const char* shape : {"{x}:{y}", "SUM(({x},{y}))", "{x} {y}"}) {
    for (const Row& row : rows) {
      std::string binds;
      std::string body = shape;
      for (const auto& [name, op] : {std::pair<std::string, std::string>{"x", row.x}, {"y", row.y}}) {
        const std::string spelled = op.empty() ? "qqzzundef" : name;
        if (!op.empty()) {
          binds += name + "," + op + ",";
        }
        body.replace(body.find("{" + name + "}"), name.size() + 2U, spelled);
      }
      const std::string src = binds.empty() ? "=" + body : "=LET(" + binds + body + ")";
      ExpectParamError(src, row.want);
    }
  }
  // Two references stay a reference under each operator (A1 holds 1).
  ExpectParamNumber("=LET(x,A1,y,A1,x:y)", 1.0);
  ExpectParamNumber("=LET(x,A1,y,A1,SUM((x,y)))", 2.0);
  ExpectParamNumber("=LET(x,A1,y,A1,x y)", 1.0);
}

// P3 caches a rich #VALUE! (GROUPBY over a function argument); H1:H3 and I1:I3 feed it. Cells answer in column K.
Workbook UnionOriginBook() {
  Workbook wb = Workbook::create();
  for (std::uint32_t r = 0; r < 3U; ++r) {
    EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0U, r, 7U, Value::number(r + 1.0))));
    EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0U, r, 8U, Value::number(10.0 * (r + 1.0)))));
  }
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 2U, 15U, "=GROUPBY(H1:H3,I1:I3,1)")));
  return wb;
}

// Each `checked` cell is saved with the same error and detail as its `like` cell.
void ExpectSameDetail(const Workbook& wb, std::uint32_t checked, std::uint32_t like) {
  const Value got = wb.sheet(0U).resolve_cell_value(checked, 10U);
  const Value want = wb.sheet(0U).resolve_cell_value(like, 10U);
  ASSERT_TRUE(got.is_error() && want.is_error()) << got.debug_to_string() << " " << want.debug_to_string();
  EXPECT_EQ(got.as_error(), want.as_error());
  const std::optional<CellErrorDetail> a = wb.sheet(0U).error_detail_at(checked, 10U);
  const std::optional<CellErrorDetail> b = wb.sheet(0U).error_detail_at(like, 10U);
  ASSERT_EQ(a.has_value(), b.has_value()) << static_cast<int>(a ? a->shape : b->shape) << " "
                                          << (a ? a->sub_type : b->sub_type) << " " << (a ? a->iftab : b->iftab);
  if (a.has_value()) {
    EXPECT_EQ(a->code, b->code);
    EXPECT_EQ(a->shape, b->shape);
    EXPECT_EQ(a->sub_type, b->sub_type);
    EXPECT_EQ(a->iftab, b->iftab);
    EXPECT_EQ(a->ptg, b->ptg);
  }
}

// Writes `formulas` down K1.. and recalculates.
void SetColumnK(Workbook& wb, const std::vector<const char*>& formulas) {
  for (std::uint32_t r = 0; r < formulas.size(); ++r) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, r, 10U, formulas[r]))) << formulas[r];
  }
  ASSERT_TRUE(static_cast<bool>(wb.ensure_calculated(default_registry())));
}

// The origin a union leaves is the one of the error it answers, whichever area that came from.
TEST(UnionErrorOrigin, TheAnsweringAreaKeepsItsOrigin) {
  Workbook wb = UnionOriginBook();
  SetColumnK(wb, {"=SUM(P3:P4)", "=SUM(FILTER(H1:H3,H1:H3>100))", "=SUM((P3:P4,FILTER(H1:H3,H1:H3>100)))",
                  "=SUM((P3:P4,H1:FILTER(H1:H3,H1:H3>100)))", "=SUM((FILTER(H1:H3,H1:H3>100),P3:P4))"});
  ASSERT_TRUE(wb.sheet(0U).error_detail_at(0U, 10U).has_value());
  for (std::uint32_t r : {2U, 3U}) {
    SCOPED_TRACE(r);
    ExpectSameDetail(wb, r, 0U);
  }
  ExpectSameDetail(wb, 4U, 1U);
}

// A union with a lone value makes its own #VALUE!, so an area read before it lends no origin.
TEST(UnionErrorOrigin, ALoneValueUnionMakesItsOwnValueError) {
  Workbook wb = UnionOriginBook();
  SetColumnK(wb, {"=SUM((H1:H2,5))", "=SUM(FILTER(H1:H3,H1:H3>100))", "=SUM((P3:P4,5))",
                  "=SUM((5,P3:P4,FILTER(H1:H3,H1:H3>100)))"});
  ExpectSameDetail(wb, 2U, 0U);
  ExpectSameDetail(wb, 3U, 1U);
}

// A union after an argument whose received error answers leaves that argument's origin in place.
TEST(UnionErrorOrigin, AnEarlierArgumentKeepsItsOrigin) {
  Workbook wb = UnionOriginBook();
  SetColumnK(wb, {"=SUM(P3:P4,H1,H2)", "=SUM(P3:P4,(H1,H2))", "=SUM(P3:P4,(H1,5))", "=MAX(P3:P4,H1,H2)",
                  "=MAX(P3:P4,(H1,FILTER(H1:H3,H1:H3>100)))", "=AVERAGE(P3,H1,H2)", "=AVERAGE(P3,(H1:H2,I1))"});
  ASSERT_TRUE(wb.sheet(0U).error_detail_at(0U, 10U).has_value());
  ExpectSameDetail(wb, 1U, 0U);
  ExpectSameDetail(wb, 2U, 0U);
  ExpectSameDetail(wb, 4U, 3U);
  ExpectSameDetail(wb, 6U, 5U);
}

// Reference-kind readers over an operator with a non-reference operand keep their results until Excel's are measured.
// AREAS of a `:` follows the evaluator's range resolution, which passes an endpoint's error on.
TEST(ReferenceOperatorReaders, NonReferenceOperandResultsHold) {
  const struct {
    const char* formula;
    const char* shown;
  } rows[] = {
      {"=ISREF(A1:NA())", "Bool(true)"},
      {"=ISREF(A1:5)", "Bool(true)"},
      {"=CELL(\"address\",A1:NA())", "Error(#VALUE!)"},
      {"=AREAS((A1,NA()))", "Error(#VALUE!)"},
      {"=AREAS(A1:NA())", "Error(#N/A)"},
      {"=AREAS(A1 NA())", "Error(#VALUE!)"},
  };
  for (const auto& row : rows) {
    EXPECT_EQ(EvalParam(row.formula).debug_to_string(), row.shown) << row.formula;
  }
}

}  // namespace
}  // namespace eval
}  // namespace formulon
