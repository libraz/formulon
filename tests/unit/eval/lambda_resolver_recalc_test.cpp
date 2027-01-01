// Recalculation of a formula that calls a lambda reached through any expression that can yield one: a LAMBDA
// written inline, a LET or LAMBDA binding, a LET body, a branch of a built-in, the result of a curried call or a
// defined name's body. The cells the invoked body reads are precedents however the lambda is reached, and a name
// bound to a lambda resolves in the scope it was bound in.

#include <chrono>
#include <cstdint>
#include <string>

#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "gtest/gtest.h"
#include "sheet.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {

struct MatrixRow {
  const char* producer;
  const char* consumer;
  bool named;
  int curry;
  const char* shadow;
};

const MatrixRow kMatrix[] = {
#include "data/lambda_resolver_matrix.inc"
};

constexpr std::uint32_t kA = 0U;
constexpr std::uint32_t kB = 1U;
constexpr std::uint32_t kC = 2U;
constexpr std::uint32_t kD = 3U;

void Number(Workbook& wb, std::uint32_t row, std::uint32_t col, double v) {
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, row, col, Value::number(v))));
}

void Recalc(Workbook& wb) {
  auto stats = wb.recalc(eval::default_registry());
  EXPECT_TRUE(static_cast<bool>(stats)) << stats.error().message();
}

void ExpectNumber(const Workbook& wb, std::uint32_t row, std::uint32_t col, double want, const std::string& what) {
  const Value v = wb.sheet(0).resolve_cell_value(row, col);
  ASSERT_TRUE(v.is_number()) << what << " -> " << v.debug_to_string();
  EXPECT_EQ(v.as_number(), want) << what;
}

// The lambda a consumer invokes, shaped for its arity, and a decoy of the same shape that reads nothing; a decoy
// result means the extractor resolved a name in the wrong scope.
struct Target {
  std::string lambda;
  std::string decoy;
  double after_a1;
};

Target TargetFor(const std::string& consumer) {
  if (consumer == "reduce") {
    return {"LAMBDA(a,x,x*Sheet1!$B$1)", "LAMBDA(a,x,0)", 10.0};
  }
  if (consumer == "byrow") {
    return {"LAMBDA(x,SUM(x)*Sheet1!$B$1)", "LAMBDA(x,0)", 10.0};
  }
  if (consumer == "makearray") {
    return {"LAMBDA(r,c,r*c*Sheet1!$A$1*Sheet1!$B$1)", "LAMBDA(r,c,0)", 10.0};
  }
  if (consumer == "range_endpoint") {
    // The call returns a reference, the far corner of the box the `:` reads.
    return {"LAMBDA(x,IF(x,Sheet1!$B$1))", "LAMBDA(x,IF(x,Sheet1!$B$2))", 5.0};
  }
  return {"LAMBDA(x,x*Sheet1!$B$1)", "LAMBDA(x,0)", 10.0};
}

std::string Produce(const std::string& producer, const Target& t) {
  if (producer == "let_alias") {
    return "LET(f," + t.lambda + ",g,f,g)";
  }
  if (producer == "let_body") {
    return "LET(f," + t.lambda + ",f)";
  }
  if (producer == "if_branch") {
    return "IF(TRUE," + t.lambda + "," + t.decoy + ")";
  }
  if (producer == "choose") {
    return "CHOOSE(1," + t.lambda + "," + t.decoy + ")";
  }
  if (producer == "curried") {
    return "LAMBDA(z," + t.lambda + ")(0)";
  }
  if (producer == "named_lambda") {
    return "PT";
  }
  if (producer == "named_let_yield") {
    return "PL";
  }
  if (producer == "param_passed") {
    return "LAMBDA(g,g)(" + t.lambda + ")";
  }
  return t.lambda;
}

std::string Consume(const std::string& consumer, const std::string& callee) {
  if (consumer == "direct_call") {
    return callee + "(A1)";
  }
  if (consumer == "paren_call") {
    return "(" + callee + ")(A1)";
  }
  if (consumer == "let_then_call") {
    return "LET(h," + callee + ",h(A1))";
  }
  if (consumer == "map") {
    return "MAP(A1," + callee + ")";
  }
  if (consumer == "reduce") {
    return "REDUCE(0,A1," + callee + ")";
  }
  if (consumer == "byrow") {
    return "SUM(BYROW(A1," + callee + "))";
  }
  if (consumer == "makearray") {
    return "SUM(MAKEARRAY(1,1," + callee + "))";
  }
  if (consumer == "param_call") {
    return "LAMBDA(k,k(A1))(" + callee + ")";
  }
  return "SUM(B2:" + callee + "(A1))";
}

// Builds the row's workbook and returns its formula. PT and PL are the producer names; PX holds the producer
// expression when the row is in named form. Under sheet_scoped those live in Sheet2's scope and the workbook
// scope holds decoys of the same names.
std::string BuildRow(Workbook& wb, const MatrixRow& row) {
  const std::string producer = row.producer;
  const std::string consumer = row.consumer;
  const std::string shadow = row.shadow;
  const Target t = TargetFor(consumer);
  const bool sheet_scoped = shadow == "sheet_scoped";
  const std::int32_t scope = sheet_scoped ? 1 : -1;
  EXPECT_TRUE(static_cast<bool>(wb.set_defined_name_scoped("PT", "=" + t.lambda, scope)));
  EXPECT_TRUE(static_cast<bool>(wb.set_defined_name_scoped("PL", "=LET(f," + t.lambda + ",f)", scope)));
  if (sheet_scoped) {
    EXPECT_TRUE(static_cast<bool>(wb.set_defined_name("PT", "=" + t.decoy)));
    EXPECT_TRUE(static_cast<bool>(wb.set_defined_name("PL", "=LET(f," + t.decoy + ",f)")));
  }
  std::string value = Produce(producer, t);
  if (row.curry == 2) {
    value = "LAMBDA(w," + value + ")";
  }
  std::string callee;
  if (row.named) {
    EXPECT_TRUE(static_cast<bool>(wb.set_defined_name_scoped("PX", "=" + value, scope)));
    callee = sheet_scoped ? "Sheet2!PX" : "PX";
  } else {
    callee = value;
  }
  if (row.curry == 2) {
    callee += "(0)";
  }
  if (shadow == "rebound") {
    return "=LET(p," + callee + ",q,p,LET(p," + t.decoy + "," + Consume(consumer, "q") + "))";
  }
  if (shadow == "param_shadows_let") {
    return "=LET(p," + t.decoy + ",LAMBDA(p," + Consume(consumer, "p") + ")(" + callee + "))";
  }
  if (shadow == "defined_shadowed") {
    return "=LET(q," + callee + ",LET(PT," + t.decoy + ",PL," + t.decoy + ",PX," + t.decoy + "," +
           Consume(consumer, "q") + "))";
  }
  return "=" + Consume(consumer, callee);
}

// Each row reads Sheet1!B1 through the lambda it calls and Sheet1!A1 as the argument; editing either one
// recalculates the formula.
TEST(LambdaResolverRecalc, ProducerConsumerMatrix) {
  for (const MatrixRow& row : kMatrix) {
    Workbook wb = Workbook::create();
    wb.add_sheet("Sheet2");
    Number(wb, 0U, kA, 1.0);
    Number(wb, 0U, kB, 3.0);
    const std::string formula = BuildRow(wb, row);
    const std::string what = std::string(row.producer) + " / " + row.consumer + " / " +
                             (row.named ? "named" : "inline") + " / curry " + std::to_string(row.curry) + " / " +
                             row.shadow + ": " + formula;
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, kD, formula))) << what;
    Recalc(wb);
    ExpectNumber(wb, 0U, kD, 3.0, what);
    Number(wb, 0U, kB, 5.0);
    Recalc(wb);
    ExpectNumber(wb, 0U, kD, 5.0, what);
    Number(wb, 0U, kA, 2.0);
    Recalc(wb);
    ExpectNumber(wb, 0U, kD, TargetFor(row.consumer).after_a1, what);
  }
}

// A name bound to a lambda resolves where it was bound: rebinding the spelling before the call changes nothing.
TEST(LambdaResolverRecalc, BindingResolvesInItsOwnScope) {
  Workbook wb = Workbook::create();
  Number(wb, 0U, kA, 1.0);
  Number(wb, 0U, kB, 3.0);
  Number(wb, 0U, kC, 4.0);
  const char* formula = "=LET(f,LAMBDA(x,x*B1),h,f,LET(f,LAMBDA(x,x*C1),h(A1)))";
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, kD, formula)));
  Recalc(wb);
  ExpectNumber(wb, 0U, kD, 3.0, formula);
  Number(wb, 0U, kB, 5.0);
  Recalc(wb);
  ExpectNumber(wb, 0U, kD, 5.0, formula);
}

// A recursive call the walk does not enter again still invokes a lambda passed to it afresh.
TEST(LambdaResolverRecalc, RecursionPassingAnotherLambdaRecalc) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("TimesB1", "=LAMBDA(x,x*$B$1)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Rec", "=LAMBDA(g,n,IF(n=0,g($A$1),Rec(g,n-1)))")));
  ASSERT_TRUE(static_cast<bool>(
      wb.set_defined_name("RecOther", "=LAMBDA(g,n,IF(n=0,g($A$1),RecOther(LAMBDA(x,x*$C$1),n-1)))")));
  Number(wb, 0U, kA, 1.0);
  Number(wb, 0U, kB, 3.0);
  Number(wb, 0U, kC, 4.0);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, kD, "=Rec(TimesB1,2)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, kD, "=RecOther(TimesB1,1)")));
  Recalc(wb);
  ExpectNumber(wb, 0U, kD, 3.0, "Rec");
  ExpectNumber(wb, 1U, kD, 4.0, "RecOther");
  Number(wb, 0U, kB, 5.0);
  Number(wb, 0U, kC, 6.0);
  Recalc(wb);
  ExpectNumber(wb, 0U, kD, 5.0, "Rec");
  ExpectNumber(wb, 1U, kD, 6.0, "RecOther");
}

// A range whose endpoint calls one of several lambdas follows the cells of the branch that returns a reference,
// whichever branch the last run took.
TEST(LambdaResolverRecalc, CalledEndpointWithARunTimeBranchRecalcs) {
  Workbook wb = Workbook::create();
  Number(wb, 0U, kA, 1.0);
  Number(wb, 0U, kB, 1.0);
  Number(wb, 1U, kB, 2.0);
  Number(wb, 2U, kB, 3.0);
  const char* formula = "=SUM(IF(A1>0,LAMBDA(x,x),LAMBDA(x,x+0))(B1):B3)";
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, kD, formula)));
  Recalc(wb);
  ExpectNumber(wb, 0U, kD, 6.0, formula);
  Number(wb, 1U, kB, 7.0);
  Recalc(wb);
  ExpectNumber(wb, 0U, kD, 11.0, formula);
  Number(wb, 0U, kA, 0.0);
  Recalc(wb);
  EXPECT_TRUE(wb.sheet(0).resolve_cell_value(0U, kD).is_error()) << formula;
  Number(wb, 0U, kA, 1.0);
  Number(wb, 2U, kB, 4.0);
  Recalc(wb);
  ExpectNumber(wb, 0U, kD, 12.0, formula);
}

// Two calls of one binding that pass different lambdas are two resolutions: the result each yields follows the
// cells its own argument reads, whichever argument comes first.
TEST(LambdaResolverRecalc, SiblingCallsOfOneBindingResolveApart) {
  Workbook wb = Workbook::create();
  Number(wb, 0U, kA, 1.0);
  Number(wb, 0U, kB, 3.0);
  Number(wb, 0U, kC, 4.0);
  const char* formulas[] = {
      "=LET(k,LAMBDA(p,p),CHOOSE(2,k(LAMBDA(y,y*B1)),k(LAMBDA(y,y*C1)))(A1))",
      "=LET(k,LAMBDA(p,p),CHOOSE(1,k(LAMBDA(y,y*B1)),k(LAMBDA(y,y*C1)))(A1))",
      "=LET(k,LAMBDA(p,p),MAP(A1,CHOOSE(2,k(LAMBDA(y,y*B1)),k(LAMBDA(y,y*C1)))))",
      "=LET(k,LAMBDA(p,p),MAP(A1,CHOOSE(1,k(LAMBDA(y,y*B1)),k(LAMBDA(y,y*C1)))))",
  };
  std::uint32_t row = 0U;
  for (const char* formula : formulas) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row++, kD, formula))) << formula;
  }
  Recalc(wb);
  Number(wb, 0U, kC, 6.0);
  Recalc(wb);
  ExpectNumber(wb, 0U, kD, 6.0, formulas[0]);
  ExpectNumber(wb, 1U, kD, 3.0, formulas[1]);
  ExpectNumber(wb, 2U, kD, 6.0, formulas[2]);
  ExpectNumber(wb, 3U, kD, 3.0, formulas[3]);
  Number(wb, 0U, kB, 5.0);
  Recalc(wb);
  ExpectNumber(wb, 1U, kD, 5.0, formulas[1]);
  ExpectNumber(wb, 3U, kD, 5.0, formulas[3]);
}

// The same with the reference the call passes read only by one of the two lambdas, so nothing but that lambda's
// invocation reads it.
TEST(LambdaResolverRecalc, SiblingCallsOfOneBindingReadTheirOwnArguments) {
  Workbook wb = Workbook::create();
  Number(wb, 0U, kA, 1.0);
  Number(wb, 1U, kA, 2.0);
  const char* formulas[] = {
      "=LET(k,LAMBDA(p,p),CHOOSE(2,k(LAMBDA(y,ROWS(y))),k(LAMBDA(y,SUM(y))))(A1:A2))",
      "=LET(k,LAMBDA(p,p),CHOOSE(1,k(LAMBDA(y,SUM(y))),k(LAMBDA(y,ROWS(y))))(A1:A2))",
  };
  std::uint32_t row = 0U;
  for (const char* formula : formulas) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row++, kD, formula))) << formula;
  }
  Recalc(wb);
  ExpectNumber(wb, 0U, kD, 3.0, formulas[0]);
  ExpectNumber(wb, 1U, kD, 3.0, formulas[1]);
  Number(wb, 1U, kA, 5.0);
  Recalc(wb);
  ExpectNumber(wb, 0U, kD, 6.0, formulas[0]);
  ExpectNumber(wb, 1U, kD, 6.0, formulas[1]);
}

// Names and lambdas that yield themselves, directly or through each other, leave the walk finite.
TEST(LambdaResolverRecalc, SelfYieldingCalleesTerminate) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("TimesB1", "=LAMBDA(x,x*$B$1)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Self", "=Self")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("NameA", "=NameB")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("NameB", "=NameA")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("Fix", "=LAMBDA(f,Fix(f))")));
  const char* formulas[] = {
      "=Self(1)",
      "=NameA(1)",
      "=(NameB)(1)",
      "=MAP(1,Self)",
      "=Fix(TimesB1)",
      "=LAMBDA(g,g(g))(LAMBDA(f,f(f)))",
      "=LET(s,LAMBDA(s,n,IF(n=0,0,s(s,n-1))),s(s,3))",
  };
  std::uint32_t row = 0U;
  for (const char* formula : formulas) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row++, kD, formula))) << formula;
  }
  Recalc(wb);
  const Value own = wb.sheet(0).resolve_cell_value(6U, kD);
  ASSERT_TRUE(own.is_number()) << own.debug_to_string();
  EXPECT_EQ(own.as_number(), 0.0);
}

// Bindings that each pick between two copies of the previous one reach one lambda by 2^n paths; resolving it
// costs what the distinct bindings cost.
TEST(LambdaResolverRecalc, DoublingBindingsResolveInLinearWork) {
  constexpr int kLevels = 24;
  // Underscored names, which no cell reference spells.
  std::string formula = "=LET(f_0,LAMBDA(x,x*B1)";
  for (int i = 1; i <= kLevels; ++i) {
    const std::string prev = "f_" + std::to_string(i - 1);
    formula += ",f_" + std::to_string(i) + ",IF(TRUE," + prev + "," + prev + ")";
  }
  const std::string last = "f_" + std::to_string(kLevels);
  formula += ",SUM(";
  for (int i = 0; i < kLevels; ++i) {
    formula += (i == 0 ? "" : ",") + last + "(A1)";
  }
  formula += "))";
  Workbook wb = Workbook::create();
  Number(wb, 0U, kA, 1.0);
  Number(wb, 0U, kB, 3.0);
  const auto start = std::chrono::steady_clock::now();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, kD, formula)));
  Recalc(wb);
  Number(wb, 0U, kB, 5.0);
  Recalc(wb);
  const auto elapsed = std::chrono::steady_clock::now() - start;
  ExpectNumber(wb, 0U, kD, 5.0 * kLevels, "doubling");
  EXPECT_LT(std::chrono::duration_cast<std::chrono::milliseconds>(elapsed).count(), 2000);
}

// The same doubling reached through a call of the bound value, so the resolution carries an argument list.
TEST(LambdaResolverRecalc, DoublingBindingsUnderACallResolveInLinearWork) {
  constexpr int kLevels = 24;
  std::string formula = "=LET(f_0,LAMBDA(y,LAMBDA(x,x*B1))";
  for (int i = 1; i <= kLevels; ++i) {
    const std::string prev = "f_" + std::to_string(i - 1);
    formula += ",f_" + std::to_string(i) + ",IF(TRUE," + prev + "," + prev + ")";
  }
  const std::string last = "f_" + std::to_string(kLevels);
  formula += ",SUM(";
  for (int i = 0; i < kLevels; ++i) {
    formula += (i == 0 ? "" : ",") + last + "(0)(A1)";
  }
  formula += "))";
  Workbook wb = Workbook::create();
  Number(wb, 0U, kA, 1.0);
  Number(wb, 0U, kB, 3.0);
  const auto start = std::chrono::steady_clock::now();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, kD, formula)));
  Recalc(wb);
  Number(wb, 0U, kB, 5.0);
  Recalc(wb);
  const auto elapsed = std::chrono::steady_clock::now() - start;
  ExpectNumber(wb, 0U, kD, 5.0 * kLevels, "doubling under a call");
  EXPECT_LT(std::chrono::duration_cast<std::chrono::milliseconds>(elapsed).count(), 2000);
}

// A `:` endpoint, or a resized value range, given by a built-in with a branch that names no reference reads its box
// whenever another branch is taken.
TEST(LambdaResolverRecalc, EndpointWithANonReferenceBranchRecalcs) {
  for (const char* formula : {"=SUM(IF(A1>0,B1,NA()):B3)", "=SUM(IFS(A1>0,B1,TRUE,NA()):B3)",
                              "=SUM(SWITCH(A1,1,B1,NA()):B3)", "=SUM(CHOOSE(A1,B1,Sheet2!B1*2):B3)",
                              "=LET(r,IF(A1>0,B1,NA()),SUM(r:B3))", "=SUMIF(C1:C3,\">0\",IF(A1>0,B1,NA()))"}) {
    Workbook wb = Workbook::create();
    wb.add_sheet("Sheet2");
    Number(wb, 0U, kA, 1.0);
    for (std::uint32_t row = 0U; row < 3U; ++row) {
      Number(wb, row, kB, 1.0 + row);
      Number(wb, row, kC, 1.0);
    }
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, kD, formula))) << formula;
    Recalc(wb);
    ExpectNumber(wb, 0U, kD, 6.0, formula);
    Number(wb, 1U, kB, 20.0);
    Recalc(wb);
    ExpectNumber(wb, 0U, kD, 24.0, formula);
  }
}

// `levels` lambdas, each calling the one before it twice in `body`, where `@` stands for that lambda.
std::string DoublingCalls(int levels, const std::string& body, const std::string& tail) {
  std::string formula = "=LET(f_0,LAMBDA(x,x*B1+0*C1)";
  for (int i = 1; i <= levels; ++i) {
    formula += ",f_" + std::to_string(i) + ",LAMBDA(x,";
    for (const char c : body) {
      formula += c == '@' ? "f_" + std::to_string(i - 1) : std::string(1, c);
    }
    formula += ")";
  }
  return formula + "," + tail + ")";
}

// Entering a formula costs time in its length, not in the calls its lambdas would make.
TEST(LambdaResolverRecalc, LambdasCallingThePreviousOneTwiceRegisterInBoundedTime) {
  for (const char* body : {"@(x)+@(x)", "@(@(x))", "@(x):@(x)", "@(x+1)+@(x+2)"}) {
    Workbook wb = Workbook::create();
    Number(wb, 0U, kB, 1.0);
    const std::string formula = DoublingCalls(40, body, "1");
    const auto start = std::chrono::steady_clock::now();
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, kD, formula)));
    Recalc(wb);
    const auto elapsed = std::chrono::steady_clock::now() - start;
    ExpectNumber(wb, 0U, kD, 1.0, body);
    EXPECT_LT(std::chrono::duration_cast<std::chrono::seconds>(elapsed).count(), 10) << body;
  }
}

// Past the walk's budget the formula still follows every cell it reads.
TEST(LambdaResolverRecalc, DeepDoublingCallsStillRecalc) {
  Workbook wb = Workbook::create();
  Number(wb, 0U, kA, 1.0);
  Number(wb, 0U, kB, 1.0);
  Number(wb, 0U, kC, 1.0);
  const std::string formula = DoublingCalls(13, "@(x)+@(x)", "f_13(A1)");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, kD, formula)));
  Recalc(wb);
  ExpectNumber(wb, 0U, kD, 8192.0, "first");
  Number(wb, 0U, kB, 3.0);
  Recalc(wb);
  ExpectNumber(wb, 0U, kD, 24576.0, "after B1");
  Number(wb, 0U, kA, 2.0);
  Recalc(wb);
  ExpectNumber(wb, 0U, kD, 49152.0, "after A1");
}

// A chain of defined names doubles as LET bindings do, with each name's lambda scanned as a value too.
TEST(LambdaResolverRecalc, NamesCallingThePreviousOneTwiceRegisterInBoundedTime) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("D_0", "=LAMBDA(x,x)")));
  for (int i = 1; i <= 40; ++i) {
    const std::string prev = "D_" + std::to_string(i - 1);
    ASSERT_TRUE(
        static_cast<bool>(wb.set_defined_name("D_" + std::to_string(i), "=LAMBDA(x," + prev + "(x)+" + prev + "(x))")));
  }
  const auto start = std::chrono::steady_clock::now();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, kD, "=LET(f,D_40,1)")));
  Recalc(wb);
  const auto elapsed = std::chrono::steady_clock::now() - start;
  ExpectNumber(wb, 0U, kD, 1.0, "names");
  EXPECT_LT(std::chrono::duration_cast<std::chrono::seconds>(elapsed).count(), 10);
}

// Past the budget, a lambda called a second time with another lambda, or as a `:` endpoint, still recalculates.
TEST(LambdaResolverRecalc, CallsPastTheBudgetFollowTheirOwnArguments) {
  const char* tails[] = {
      "h,LAMBDA(g,g(1)),0*f_13(1)+h(LAMBDA(y,y))+h(LAMBDA(y,y*B1))",
      "e,LAMBDA(r,r),0*f_13(1)+SUM(e(A1):A1)+SUM(e(A1):B1)-1",
  };
  for (const char* tail : tails) {
    Workbook wb = Workbook::create();
    Number(wb, 0U, kA, 1.0);
    Number(wb, 0U, kB, 2.0);
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, kD, DoublingCalls(13, "@(x)+@(x)", tail)))) << tail;
    Recalc(wb);
    ExpectNumber(wb, 0U, kD, 3.0, tail);
    Number(wb, 0U, kB, 5.0);
    Recalc(wb);
    ExpectNumber(wb, 0U, kD, 6.0, tail);
  }
}

}  // namespace
}  // namespace formulon
