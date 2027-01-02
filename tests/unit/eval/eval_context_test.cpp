//
// Unit tests for `EvalContext::resolve_ref`. These tests exercise the
// semantics table documented on the header directly — constructing
// `parser::Reference` objects by hand so the parser, arena, and AST are not
// on the critical path.

#include "eval/eval_context.h"

#include <cstdint>
#include <optional>
#include <string>

#include "eval/adhoc_eval.h"
#include "eval/eval_state.h"
#include "eval/function_registry.h"
#include "eval/iterative_solver.h"
#include "eval/recalc_engine.h"
#include "gtest/gtest.h"
#include "parser/reference.h"
#include "sheet.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

// Builds a local A1 reference at (row, col). Defaults match the parser's
// output for a plain, unqualified, not-absolute A1 lexeme.
parser::Reference MakeLocalRef(std::uint32_t row, std::uint32_t col) {
  parser::Reference ref;
  ref.row = row;
  ref.col = col;
  return ref;
}

TEST(EvalContextResolve, NoBoundSheet_ReturnsName) {
  const EvalContext ctx;
  const Value v = ctx.resolve_ref(MakeLocalRef(0, 0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Name);
}

TEST(EvalContextResolve, MissingCell_ReturnsBlank) {
  Sheet sheet("Sheet1");
  const EvalContext ctx(sheet);
  const Value v = ctx.resolve_ref(MakeLocalRef(0, 0));
  EXPECT_TRUE(v.is_blank());
}

TEST(EvalContextResolve, LiteralNumberCell_ReturnsNumber) {
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::number(42.0));
  const EvalContext ctx(sheet);
  const Value v = ctx.resolve_ref(MakeLocalRef(0, 0));
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 42.0);
}

TEST(EvalContextResolve, LiteralTextCell_ReturnsText) {
  Sheet sheet("Sheet1");
  sheet.set_cell_value(1, 2, Value::text("hello"));
  const EvalContext ctx(sheet);
  const Value v = ctx.resolve_ref(MakeLocalRef(1, 2));
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "hello");
}

TEST(EvalContextResolve, LiteralBoolCell_ReturnsBool) {
  Sheet sheet("Sheet1");
  sheet.set_cell_value(3, 4, Value::boolean(true));
  const EvalContext ctx(sheet);
  const Value v = ctx.resolve_ref(MakeLocalRef(3, 4));
  ASSERT_TRUE(v.is_boolean());
  EXPECT_TRUE(v.as_boolean());
}

TEST(EvalContextResolve, FormulaCellWithBlankCache_ReturnsBlank) {
  Sheet sheet("Sheet1");
  // Formula cells store blank in cached_value until the evaluator populates
  // them (a later increment); this resolve_ref hands back the cache verbatim.
  sheet.set_cell_formula(0, 0, "=1+1");
  const EvalContext ctx(sheet);
  const Value v = ctx.resolve_ref(MakeLocalRef(0, 0));
  EXPECT_TRUE(v.is_blank());
}

TEST(EvalContextResolve, CrossSheet_ReturnsRef) {
  Sheet sheet("Sheet1");
  const EvalContext ctx(sheet);
  parser::Reference ref = MakeLocalRef(0, 0);
  ref.sheet = std::string_view("Other");
  const Value v = ctx.resolve_ref(ref);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

TEST(EvalContextResolve, FullColumn_ReturnsValue) {
  Sheet sheet("Sheet1");
  const EvalContext ctx(sheet);
  parser::Reference ref = MakeLocalRef(0, 0);
  ref.is_full_col = true;
  const Value v = ctx.resolve_ref(ref);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(EvalContextResolve, FullRow_ReturnsValue) {
  Sheet sheet("Sheet1");
  const EvalContext ctx(sheet);
  parser::Reference ref = MakeLocalRef(0, 0);
  ref.is_full_row = true;
  const Value v = ctx.resolve_ref(ref);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(EvalContextResolve, RowAtMax_ReturnsRef) {
  Sheet sheet("Sheet1");
  const EvalContext ctx(sheet);
  const Value v = ctx.resolve_ref(MakeLocalRef(Sheet::kMaxRows, 0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

TEST(EvalContextResolve, ColAtMax_ReturnsRef) {
  Sheet sheet("Sheet1");
  const EvalContext ctx(sheet);
  const Value v = ctx.resolve_ref(MakeLocalRef(0, Sheet::kMaxCols));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

TEST(EvalContextResolve, CurrentSheetAccessor_ReflectsBinding) {
  const EvalContext unbound;
  EXPECT_EQ(unbound.current_sheet(), nullptr);

  Sheet sheet("Sheet1");
  const EvalContext bound(sheet);
  EXPECT_EQ(bound.current_sheet(), &sheet);
}

TEST(EvalContextResolve, CurrentSheetIndex_StableAcrossRepeatsAndCopies) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Second");
  wb.add_sheet("Third");
  const EvalContext ctx = EvalContext::workbook_only(wb, wb.sheet(1));
  EXPECT_EQ(ctx.current_sheet_index(), std::optional<std::uint32_t>(1U));
  EXPECT_EQ(ctx.current_sheet_index(), std::optional<std::uint32_t>(1U));
  EXPECT_EQ(ctx.with_date1904(true).current_sheet_index(), std::optional<std::uint32_t>(1U));

  Sheet stray("Stray");
  const EvalContext unowned = EvalContext::workbook_only(wb, stray);
  EXPECT_EQ(unowned.current_sheet_index(), std::nullopt);
  EXPECT_EQ(unowned.current_sheet_index(), std::nullopt);
  EXPECT_EQ(EvalContext(stray).current_sheet_index(), std::nullopt);
}

// ---------------------------------------------------------------------------
// Recursive overload (`resolve_ref` + EvalState)
// ---------------------------------------------------------------------------

// Resolves `(row, col)` on `sheet` with the supplied recursive `state`,
// using a fresh-per-call arena to keep text payloads alive for the caller.
Value ResolveWithState(const Sheet& sheet, EvalState& state, std::uint32_t row, std::uint32_t col) {
  static thread_local Arena arena;
  arena.reset();
  const eval::EvalContext ctx(sheet, state);
  const parser::Reference ref = MakeLocalRef(row, col);
  return ctx.resolve_ref(ref, arena, eval::default_registry());
}

TEST(EvalContextRecursive, FormulaCellResolvesToResult) {
  Sheet sheet("Sheet1");
  sheet.set_cell_formula(0, 0, "=1+2");
  EvalState state;
  const Value v = ResolveWithState(sheet, state, 0, 0);
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 3.0);
}

TEST(EvalContextRecursive, FormulaReferencingLiteralCell) {
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::number(5.0));
  sheet.set_cell_formula(1, 0, "=A1+1");
  EvalState state;
  const Value v = ResolveWithState(sheet, state, 1, 0);
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 6.0);
}

TEST(EvalContextRecursive, FormulaChain) {
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::number(5.0));
  sheet.set_cell_formula(1, 0, "=A1+1");
  sheet.set_cell_formula(2, 0, "=A2*2");
  EvalState state;
  const Value v = ResolveWithState(sheet, state, 2, 0);
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 12.0);
}

TEST(EvalContextFormulaEntry, QualifiedBuiltinIsRejectedByAdhocAndRecursivePaths) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name_scoped("SUM", "LAMBDA(x,x+100)", 0)));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=Sheet1!SUM(7)")));

  Arena adhoc_arena;
  const Value adhoc = evaluate_formula_text(wb, sheet, 0U, 0U, "=Sheet1!SUM(7)", adhoc_arena, default_registry());
  ASSERT_TRUE(adhoc.is_error()) << adhoc.debug_to_string();
  EXPECT_EQ(adhoc.as_error(), ErrorCode::Name);

  EvalState state;
  EvalContext ctx(wb, sheet, state);
  parser::Reference ref = MakeLocalRef(0U, 1U);  // B1 stores the same invalid entry.
  Arena recursive_arena;
  const Value recursive = ctx.resolve_ref(ref, recursive_arena, default_registry());
  ASSERT_TRUE(recursive.is_error()) << recursive.debug_to_string();
  EXPECT_EQ(recursive.as_error(), ErrorCode::Name);

  Arena cf_arena;
  EXPECT_FALSE(evaluate_cf_formula(wb, sheet, 0U, 0U, 0U, 0U, "=Sheet1!SUM(7)", cf_arena, default_registry()));
  EXPECT_TRUE(evaluate_cf_formula(wb, sheet, 0U, 0U, 0U, 0U, "=1", cf_arena, default_registry()));
}

TEST(EvalContextRecursive, ReadOnlyRangeUsesCommittedSpillAnchorScalar) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=SEQUENCE(5)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));

  Arena arena;
  const Value sum = evaluate_formula_text(wb, wb.sheet(0), 0U, 25U, "=SUM(A:A)", arena, default_registry());
  ASSERT_TRUE(sum.is_number());
  EXPECT_EQ(sum.as_number(), 15.0);

  arena.reset();
  const Value count = evaluate_formula_text(wb, wb.sheet(0), 0U, 25U, "=COUNT(A:A)", arena, default_registry());
  ASSERT_TRUE(count.is_number());
  EXPECT_EQ(count.as_number(), 5.0);

  // Keep formula re-resolution live: a committed spill does not suppress a
  // fresh recursive evaluation when a dependency changes after recalc. The
  // scalar adhoc surface should see the new top-left value rather than the
  // stale committed anchor cache.
  Workbook fresh = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(fresh.set_cell_value(0U, 0U, 5U, Value::number(0.0))));  // F1
  ASSERT_TRUE(static_cast<bool>(fresh.set_cell_formula(0U, 0U, 0U, "=SEQUENCE(5)+F1")));
  ASSERT_TRUE(static_cast<bool>(fresh.recalc(default_registry())));
  ASSERT_TRUE(static_cast<bool>(fresh.set_cell_value(0U, 0U, 5U, Value::number(10.0))));
  arena.reset();
  const Value fresh_anchor = evaluate_formula_text(fresh, fresh.sheet(0), 0U, 25U, "=A1", arena, default_registry());
  ASSERT_TRUE(fresh_anchor.is_number());
  EXPECT_EQ(fresh_anchor.as_number(), 11.0);

  // The second column contains only phantom cells after a 3x2 spill. This
  // also proves the read_range fix handles a committed anchor outside the
  // queried column while resolving the phantom-only B:B extent.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=SEQUENCE(3,2)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  arena.reset();
  const Value phantom_column = evaluate_formula_text(wb, wb.sheet(0), 0U, 25U, "=SUM(B:B)", arena, default_registry());
  ASSERT_TRUE(phantom_column.is_number());
  EXPECT_EQ(phantom_column.as_number(), 12.0);
}

// fm_sheet_evaluate_formula_array documents ad-hoc evaluation as a single
// pass decoupled from iterative calc: a self-reference reads the cell's
// cached value, so "=A1+1" anchored at A1 returns cached-value-plus-one.
TEST(EvalContextRecursive, ReadOnlyEvalIgnoresIterativeCalcOnSelfReference) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 0U, Value::number(7.0))));  // A1
  IterativeOptions opts;
  opts.enabled = true;
  opts.max_iterations = 50U;
  wb.set_iterative_options(opts);

  Arena arena;
  const Value result = evaluate_formula_text(wb, wb.sheet(0), 0U, 0U, "=A1+1", arena, default_registry());
  ASSERT_TRUE(result.is_number());
  EXPECT_EQ(result.as_number(), 8.0);
}

namespace {

double adhoc_number(const Workbook& wb, std::uint32_t row, std::uint32_t col, const char* formula) {
  Arena arena;
  const Value v = evaluate_formula_text(wb, wb.sheet(0), row, col, formula, arena, default_registry());
  EXPECT_TRUE(v.is_number()) << formula;
  return v.is_number() ? v.as_number() : -1.0;
}

}  // namespace

// Ad-hoc evaluation is Excel's Application.Evaluate: a read of the anchor gives the anchor's current value,
// never a cycle result, in either calculation mode.
TEST(EvalContextRecursive, AdhocReadOfTheAnchorGivesItsCurrentValue) {
  Workbook wb = Workbook::create();
  EXPECT_EQ(adhoc_number(wb, 0U, 0U, "=A1+1"), 1.0);
  EXPECT_EQ(adhoc_number(wb, 0U, 0U, "=SUM(A1,2)"), 2.0);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 0U, Value::number(7.0))));
  EXPECT_EQ(adhoc_number(wb, 0U, 0U, "=A1+1"), 8.0);
  EXPECT_EQ(adhoc_number(wb, 0U, 0U, "=A1*2"), 14.0);
  EXPECT_EQ(adhoc_number(wb, 0U, 0U, "=COUNTA(A1)"), 1.0);
}

TEST(EvalContextRecursive, AdhocReadOfTheAnchorIsTheSameUnderManualCalc) {
  Workbook wb = Workbook::create();
  wb.set_calc_mode(CalcMode::kManual);
  EXPECT_EQ(adhoc_number(wb, 0U, 0U, "=A1+1"), 1.0);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 0U, Value::number(5.0))));
  EXPECT_EQ(adhoc_number(wb, 0U, 0U, "=A1+1"), 6.0);
}

TEST(EvalContextRecursive, AdhocFormulaNotTouchingAnchorIsUnchanged) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 1U, Value::number(4.0))));  // B1
  EXPECT_EQ(adhoc_number(wb, 0U, 0U, "=1+2"), 3.0);
  EXPECT_EQ(adhoc_number(wb, 0U, 0U, "=B1+1"), 5.0);
  EXPECT_EQ(adhoc_number(wb, 0U, 2U, "=B1*2"), 8.0);
}

namespace {

// A1 = A1+1 (a self cycle) and its reader D1 = 10*A1, calculated once.
Workbook settled_self_cycle(bool iterate) {
  Workbook wb = Workbook::create();
  wb.set_calc_mode(CalcMode::kManual);
  IterativeOptions opts;
  opts.enabled = iterate;
  opts.max_iterations = 3U;
  wb.set_iterative_options(opts);
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=A1+1")));
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 3U, "=10*A1")));
  EXPECT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  return wb;
}

}  // namespace

TEST(EvalContextRecursive, AdhocReadOfIterativeCycleMemberGivesStoredValue) {
  const Workbook wb = settled_self_cycle(true);
  const Value stored = wb.sheet(0).resolve_cell_value(0U, 0U);
  ASSERT_TRUE(stored.is_number());
  ASSERT_GT(stored.as_number(), 0.0);
  const double member = stored.as_number();
  EXPECT_EQ(adhoc_number(wb, 0U, 25U, "=A1"), member);
  EXPECT_EQ(adhoc_number(wb, 0U, 25U, "=A1"), member);
  EXPECT_EQ(adhoc_number(wb, 0U, 25U, "=D1"), 10.0 * member);
  EXPECT_EQ(adhoc_number(wb, 0U, 25U, "=D1"), 10.0 * member);
  EXPECT_EQ(adhoc_number(wb, 0U, 25U, "=D1+A1"), 11.0 * member);
  EXPECT_EQ(wb.sheet(0).resolve_cell_value(0U, 0U).as_number(), member);
}

TEST(EvalContextRecursive, AdhocCfFormulaReadsIterativeCycleMemberStoredValue) {
  const Workbook wb = settled_self_cycle(true);
  const double member = wb.sheet(0).resolve_cell_value(0U, 0U).as_number();
  const std::string stored = std::to_string(static_cast<long long>(member));
  ASSERT_EQ(static_cast<double>(static_cast<long long>(member)), member);
  for (int pass = 0; pass < 2; ++pass) {
    Arena arena;
    EXPECT_TRUE(evaluate_cf_formula(wb, wb.sheet(0), 0U, 25U, 0U, 25U, "=A1=" + stored, arena, default_registry()));
    EXPECT_TRUE(evaluate_cf_formula(wb, wb.sheet(0), 0U, 25U, 0U, 25U, "=D1=10*" + stored, arena, default_registry()));
  }
}

// With iteration off the ad-hoc read of a cycle is the recursive resolver's, unchanged.
TEST(EvalContextRecursive, AdhocReadOfCycleWithoutIterationMatchesRecursiveResolve) {
  const Workbook wb = settled_self_cycle(false);
  for (const std::uint32_t col : {0U, 3U}) {
    EvalState state;
    Arena resolve_arena;
    const EvalContext ctx(wb, wb.sheet(0), state);
    const Value resolved = ctx.resolve_ref(MakeLocalRef(0U, col), resolve_arena, default_registry());
    Arena arena;
    const Value adhoc =
        evaluate_formula_text(wb, wb.sheet(0), 0U, 25U, col == 0U ? "=A1" : "=D1", arena, default_registry());
    EXPECT_EQ(adhoc.debug_to_string(), resolved.debug_to_string()) << col;
  }
}

TEST(EvalContextRecursive, ReadOnlyThreeDRangeUsesScalarFormulaAnchors) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");
  wb.add_sheet("Sheet3");
  for (std::uint32_t sheet_index = 0U; sheet_index < 3U; ++sheet_index) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(sheet_index, 0U, 0U, "=SEQUENCE(3,2)")));
  }
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));

  Arena arena;
  const Value sum_a =
      evaluate_formula_text(wb, wb.sheet(0), 0U, 25U, "=SUM(Sheet1:Sheet3!A:A)", arena, default_registry());
  ASSERT_TRUE(sum_a.is_number());
  EXPECT_EQ(sum_a.as_number(), 27.0);

  arena.reset();
  const Value sum_b =
      evaluate_formula_text(wb, wb.sheet(0), 0U, 25U, "=SUM(Sheet1:Sheet3!B:B)", arena, default_registry());
  ASSERT_TRUE(sum_b.is_number());
  EXPECT_EQ(sum_b.as_number(), 36.0);

  arena.reset();
  const Value direct_anchor = evaluate_formula_text(wb, wb.sheet(0), 0U, 25U, "=A1", arena, default_registry());
  ASSERT_TRUE(direct_anchor.is_number());
  EXPECT_EQ(direct_anchor.as_number(), 1.0);

  arena.reset();
  const Value explicit_spill = evaluate_formula_text_array(wb, wb.sheet(0), 0U, 25U, "=A1#", arena, default_registry());
  ASSERT_TRUE(explicit_spill.is_array());
  EXPECT_EQ(explicit_spill.as_array_rows(), 3U);
  EXPECT_EQ(explicit_spill.as_array_cols(), 2U);
  EXPECT_EQ(explicit_spill.as_array_cells()[0].as_number(), 1.0);
  EXPECT_EQ(explicit_spill.as_array_cells()[5].as_number(), 6.0);
}

TEST(EvalContextRecursive, ThreeDReferenceContinuedByColonIsValueError) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");
  wb.add_sheet("Sheet3");
  Arena arena;
  for (const char* formula :
       {"=SUM(Sheet2:Sheet3!A:A:B2)", "=SUM(Sheet2:Sheet3!A1:B2:C3)", "=SUM(Sheet2:Sheet3!A:A:B:B)",
        "=SUM(Sheet2:Sheet3!1:1:2:2)", "=SUM(Sheet2:Sheet3!A1:B2:Sheet2!C3)", "=ROWS(Sheet2:Sheet3!A:A:B2)"}) {
    arena.reset();
    const Value v = evaluate_formula_text(wb, wb.sheet(0), 0U, 25U, formula, arena, default_registry());
    ASSERT_TRUE(v.is_error()) << formula;
    EXPECT_EQ(v.as_error(), ErrorCode::Value) << formula;
  }
  arena.reset();
  const Value plain =
      evaluate_formula_text(wb, wb.sheet(0), 0U, 25U, "=SUM(Sheet2:Sheet3!A1:B2)", arena, default_registry());
  ASSERT_TRUE(plain.is_number());
}

TEST(EvalContextRecursive, ThreeDReferenceOperandOfIntersectionIsValueError) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");
  wb.add_sheet("Sheet3");
  Sheet& s2 = wb.sheet(1);
  Sheet& s3 = wb.sheet(2);
  s2.set_cell_value(4U, 0U, Value::number(1.0));
  s2.set_cell_value(0U, 1U, Value::number(10.0));
  s2.set_cell_value(2U, 1U, Value::number(100.0));
  s3.set_cell_value(6U, 0U, Value::number(1000.0));
  s3.set_cell_value(1U, 1U, Value::number(5.0));
  s3.set_cell_value(0U, 2U, Value::number(7.0));
  Arena arena;
  for (const char* formula :
       {"=SUM(Sheet2:Sheet3!A1:B2 Sheet2:Sheet3!B2)", "=SUM(Sheet2:Sheet3!A1:B2 B2)", "=SUM(B2 Sheet2:Sheet3!A1:B2)"}) {
    arena.reset();
    const Value v = evaluate_formula_text(wb, wb.sheet(0), 0U, 25U, formula, arena, default_registry());
    ASSERT_TRUE(v.is_error()) << formula;
    EXPECT_EQ(v.as_error(), ErrorCode::Value) << formula;
  }
  arena.reset();
  const Value isref = evaluate_formula_text(wb, wb.sheet(0), 0U, 25U, "=ISREF(Sheet2:Sheet3!A1 Sheet2:Sheet3!A1)",
                                            arena, default_registry());
  ASSERT_TRUE(isref.is_boolean());
  EXPECT_FALSE(isref.as_boolean());
}

// A reference union holding a 3-D reference is #NAME? as a whole; one spanning two sheets is #VALUE!.
TEST(EvalContextRecursive, UnionWithThreeDReferenceIsNameAndAcrossSheetsIsValue) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");
  wb.add_sheet("Sheet3");
  wb.sheet(0).set_cell_value(1U, 1U, Value::number(3.0));
  wb.sheet(1).set_cell_value(0U, 1U, Value::number(10.0));
  wb.sheet(2).set_cell_value(1U, 1U, Value::number(5.0));
  Arena arena;
  const auto run = [&](const char* formula) {
    arena.reset();
    return evaluate_formula_text(wb, wb.sheet(0), 0U, 25U, formula, arena, default_registry());
  };
  for (const char* formula :
       {"=SUM((Sheet2:Sheet3!A1:B2,B2))", "=SUM((B2,Sheet2:Sheet3!A1:B2))", "=SUM((Sheet2:Sheet2!A1:B2,B2))",
        "=SUM(((Sheet2:Sheet3!A1:B2),B2))", "=AREAS((Sheet2:Sheet3!A1,B2))", "=AGGREGATE(9,0,(Sheet2:Sheet3!A1,B2))"}) {
    const Value v = run(formula);
    ASSERT_TRUE(v.is_error()) << formula;
    EXPECT_EQ(v.as_error(), ErrorCode::Name) << formula;
  }
  const Value count = run("=COUNT((Sheet2:Sheet3!A1:B2,B2))");
  ASSERT_TRUE(count.is_number());
  EXPECT_EQ(count.as_number(), 0.0);
  const Value across = run("=SUM((Sheet2!A1:B2,B2))");
  ASSERT_TRUE(across.is_error());
  EXPECT_EQ(across.as_error(), ErrorCode::Value);
  const Value same = run("=SUM((Sheet1!A1:B2,B2))");
  ASSERT_TRUE(same.is_number());
  EXPECT_EQ(same.as_number(), 6.0);
  const Value plain = run("=SUM(Sheet2:Sheet3!A1:B2,B2)");
  ASSERT_TRUE(plain.is_number());
  EXPECT_EQ(plain.as_number(), 18.0);
}

// A 3-D reference inside grouping parentheses is no reference: its value is #NAME? everywhere.
TEST(EvalContextRecursive, GroupedThreeDReferenceIsName) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");
  wb.add_sheet("Sheet3");
  wb.sheet(1).set_cell_value(0U, 1U, Value::number(10.0));
  wb.sheet(2).set_cell_value(1U, 1U, Value::number(5.0));
  Arena arena;
  const auto run = [&](const char* formula) {
    arena.reset();
    return evaluate_formula_text(wb, wb.sheet(0), 0U, 25U, formula, arena, default_registry());
  };
  for (const char* formula :
       {"=SUM((Sheet2:Sheet3!A1:B2))", "=SUM(((Sheet2:Sheet3!A1:B2)))", "=SUM((Sheet2:Sheet2!A1:B2))",
        "=(Sheet2:Sheet3!B1)", "=MAX((Sheet2:Sheet3!B1))", "=SUM((Sheet2:Sheet3!B1)*2)",
        "=SUMPRODUCT((Sheet2:Sheet3!A1:B2))", "=AREAS((Sheet2:Sheet3!A1))", "=ROWS((Sheet2:Sheet3!A1:B2))",
        "=INDEX((Sheet2:Sheet3!A1:B2),1,1)", "=COUNTBLANK((Sheet2:Sheet3!A1))", "=N((Sheet2:Sheet3!B1))"}) {
    const Value v = run(formula);
    ASSERT_TRUE(v.is_error()) << formula;
    EXPECT_EQ(v.as_error(), ErrorCode::Name) << formula;
  }
  const Value count = run("=COUNT((Sheet2:Sheet3!A1:B2))");
  ASSERT_TRUE(count.is_number());
  EXPECT_EQ(count.as_number(), 0.0);
  const Value counta = run("=COUNTA((Sheet2:Sheet3!B1))");
  ASSERT_TRUE(counta.is_number());
  EXPECT_EQ(counta.as_number(), 1.0);
  const Value isref = run("=ISREF((Sheet2:Sheet3!A1))");
  ASSERT_TRUE(isref.is_boolean());
  EXPECT_FALSE(isref.as_boolean());
  const Value bare = run("=Sheet2:Sheet3!B1");
  ASSERT_TRUE(bare.is_error());
  EXPECT_EQ(bare.as_error(), ErrorCode::Ref);
  const Value plain = run("=SUM(Sheet2:Sheet3!A1:B2)");
  ASSERT_TRUE(plain.is_number());
  EXPECT_EQ(plain.as_number(), 15.0);
}

// SUBTOTAL, AGGREGATE and COUNTBLANK take no 3-D reference, and COUNTBLANK no union.
TEST(EvalContextRecursive, SubtotalAggregateAndCountblankRefuseAThreeDReference) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");
  wb.add_sheet("Sheet3");
  wb.sheet(1).set_cell_value(0U, 0U, Value::number(2.0));
  wb.sheet(2).set_cell_value(0U, 0U, Value::number(3.0));
  Arena arena;
  for (const char* formula :
       {"=SUBTOTAL(9,Sheet1:Sheet3!A1)", "=SUBTOTAL(2,Sheet1:Sheet3!A1)", "=SUBTOTAL(3,Sheet1:Sheet3!A1)",
        "=AGGREGATE(9,6,Sheet1:Sheet3!A1)", "=COUNTBLANK(Sheet2:Sheet3!A1)", "=COUNTBLANK((A1,B1))"}) {
    arena.reset();
    const Value v = evaluate_formula_text(wb, wb.sheet(0), 0U, 25U, formula, arena, default_registry());
    ASSERT_TRUE(v.is_error()) << formula;
    EXPECT_EQ(v.as_error(), ErrorCode::Value) << formula;
  }
}

TEST(EvalContextRecursive, MutableThreeDRangeUsesScalarFormulaAnchors) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");
  wb.add_sheet("Sheet3");
  for (std::uint32_t sheet_index = 0U; sheet_index < 3U; ++sheet_index) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(sheet_index, 0U, 0U, "=SEQUENCE(3,2)")));
  }
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 3U, "=SUM(Sheet1:Sheet3!A:A)")));

  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  const Value aggregate = wb.sheet(0).resolve_cell_value(0U, 3U);
  ASSERT_TRUE(aggregate.is_number());
  EXPECT_EQ(aggregate.as_number(), 27.0);
}

TEST(EvalContextRecursive, DirectCycleReturnsZero) {
  // A cell reading itself is its cycle's only member, which Excel leaves at 0.
  Sheet sheet("Sheet1");
  sheet.set_cell_formula(0, 0, "=A1");
  EvalState state;
  const Value v = ResolveWithState(sheet, state, 0, 0);
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(EvalContextRecursive, IndirectCycleReturnsRef) {
  Sheet sheet("Sheet1");
  sheet.set_cell_formula(0, 0, "=A2");
  sheet.set_cell_formula(1, 0, "=A1");
  EvalState state;
  const Value v = ResolveWithState(sheet, state, 0, 0);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

TEST(EvalContextRecursive, ThreeCellCycle) {
  Sheet sheet("Sheet1");
  sheet.set_cell_formula(0, 0, "=A2");
  sheet.set_cell_formula(1, 0, "=A3");
  sheet.set_cell_formula(2, 0, "=A1");
  EvalState state;
  const Value v = ResolveWithState(sheet, state, 0, 0);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

TEST(EvalContextRecursive, FormulaDiv0Propagates) {
  Sheet sheet("Sheet1");
  sheet.set_cell_formula(0, 0, "=1/0");
  EvalState state;
  const Value v = ResolveWithState(sheet, state, 0, 0);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(EvalContextRecursive, FormulaParseErrorReturnsName) {
  Sheet sheet("Sheet1");
  // Panic-mode recovery substitutes an ErrorPlaceholder; the evaluator
  // converts that to #NAME? at evaluation time.
  sheet.set_cell_formula(0, 0, "=???");
  EvalState state;
  const Value v = ResolveWithState(sheet, state, 0, 0);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Name);
}

TEST(EvalContextRecursive, MemoizationReusesResult) {
  Sheet sheet("Sheet1");
  sheet.set_cell_formula(0, 0, "=42");
  EvalState state;
  // First call populates the memo.
  const Value v1 = ResolveWithState(sheet, state, 0, 0);
  ASSERT_TRUE(v1.is_number());
  EXPECT_EQ(v1.as_number(), 42.0);
  const Value* memoised = state.lookup_memo(&sheet, 0, 0);
  ASSERT_NE(memoised, nullptr);
  EXPECT_EQ(memoised->as_number(), 42.0);

  // Second call hits the memo and still returns the same result.
  const Value v2 = ResolveWithState(sheet, state, 0, 0);
  ASSERT_TRUE(v2.is_number());
  EXPECT_EQ(v2.as_number(), 42.0);
}

// Verifies the recursive resolver tolerates `formula_text` stored with the
// leading `=` prefix retained — `Sheet::set_cell_formula` stores whatever
// the caller hands it verbatim, and external readers occasionally leave the
// `=` in place. The shared `strip_formula_prefix` helper plus the parser's
// own optional-prefix handling must combine to yield the same answer for
// `=A1+1` and `A1+1`. INDIRECT exercises the recursive path explicitly.
TEST(EvalContextRecursive, FormulaTextWithEqualsPrefixParsesCleanly) {
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::number(7.0));
  // Leading `=` deliberately preserved.
  sheet.set_cell_formula(1, 0, "=A1+1");
  EvalState state;
  const Value v = ResolveWithState(sheet, state, 1, 0);
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 8.0);
}

TEST(EvalContextRecursive, FormulaTextIndirectThroughEqualsPrefixedCell) {
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::number(11.0));
  // Cell B1 holds a formula stored WITH the `=` prefix that resolves
  // through INDIRECT — the recursive resolve path in eval_context.cpp
  // must strip the prefix before parsing or the parser sees `=` as the
  // top-level token. ROW(...) / column-only inference avoids relying on
  // INDIRECT(textfn) coverage.
  sheet.set_cell_formula(0, 1, "=INDIRECT(\"A1\")+1");
  EvalState state;
  const Value v = ResolveWithState(sheet, state, 0, 1);
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 12.0);
}

TEST(EvalContextRecursive, WithoutStateFormulaCellStillReturnsCachedValue) {
  Sheet sheet("Sheet1");
  sheet.set_cell_formula(0, 0, "=1+1");
  // 3-arg overload with state_ == nullptr must agree with the 1-arg form:
  // formula cell -> cached_value (blank by construction).
  Arena arena;
  const eval::EvalContext ctx(sheet);
  const Value v = ctx.resolve_ref(MakeLocalRef(0, 0), arena, eval::default_registry());
  EXPECT_TRUE(v.is_blank());
}

TEST(EvalContextRecursive, LiteralCellViaRecursiveOverload) {
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::number(7.0));
  EvalState state;
  const Value v = ResolveWithState(sheet, state, 0, 0);
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 7.0);
  // Literals are not pushed onto the stack and not memoised.
  EXPECT_EQ(state.depth(), 0U);
  EXPECT_EQ(state.lookup_memo(&sheet, 0, 0), nullptr);
}

TEST(EvalContextRecursive, NestedFormulaPreservesStackBalance) {
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::number(5.0));
  sheet.set_cell_formula(1, 0, "=A1+1");
  sheet.set_cell_formula(2, 0, "=A2*2");
  EvalState state;
  const Value v = ResolveWithState(sheet, state, 2, 0);
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 12.0);
  EXPECT_EQ(state.depth(), 0U);
}

// ---------------------------------------------------------------------------
// expand_range - rectangle flattening used by aggregator functions
// ---------------------------------------------------------------------------

// Helper: invoke `expand_range` on a literal-cell-only sheet (no EvalState
// needed). Uses a fresh-per-call arena to keep text payloads readable.
Expected<std::vector<Value>, ErrorCode> ExpandRange(const Sheet& sheet, const parser::Reference& lhs,
                                                    const parser::Reference& rhs) {
  static thread_local Arena arena;
  arena.reset();
  const eval::EvalContext ctx(sheet);
  return ctx.expand_range(lhs, rhs, arena, eval::default_registry());
}

TEST(EvalContextExpandRange, UnboundContext_ReturnsName) {
  const eval::EvalContext ctx;
  static thread_local Arena arena;
  arena.reset();
  auto result = ctx.expand_range(MakeLocalRef(0, 0), MakeLocalRef(2, 0), arena, eval::default_registry());
  ASSERT_FALSE(result);
  EXPECT_EQ(result.error(), ErrorCode::Name);
}

TEST(EvalContextExpandRange, SingleCell_ReturnsOne) {
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::number(42.0));
  auto result = ExpandRange(sheet, MakeLocalRef(0, 0), MakeLocalRef(0, 0));
  ASSERT_TRUE(result);
  ASSERT_EQ(result.value().size(), 1u);
  ASSERT_TRUE(result.value()[0].is_number());
  EXPECT_EQ(result.value()[0].as_number(), 42.0);
}

TEST(EvalContextExpandRange, ThreeCellColumn_ReturnsThreeInRowMajor) {
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::number(1.0));
  sheet.set_cell_value(1, 0, Value::number(2.0));
  sheet.set_cell_value(2, 0, Value::number(3.0));
  auto result = ExpandRange(sheet, MakeLocalRef(0, 0), MakeLocalRef(2, 0));
  ASSERT_TRUE(result);
  ASSERT_EQ(result.value().size(), 3u);
  EXPECT_EQ(result.value()[0].as_number(), 1.0);
  EXPECT_EQ(result.value()[1].as_number(), 2.0);
  EXPECT_EQ(result.value()[2].as_number(), 3.0);
}

TEST(EvalContextExpandRange, TwoByTwo_RowMajorOrder) {
  Sheet sheet("Sheet1");
  // A1=1, B1=2, A2=3, B2=4. Row-major expansion yields [A1, B1, A2, B2].
  sheet.set_cell_value(0, 0, Value::number(1.0));
  sheet.set_cell_value(0, 1, Value::number(2.0));
  sheet.set_cell_value(1, 0, Value::number(3.0));
  sheet.set_cell_value(1, 1, Value::number(4.0));
  auto result = ExpandRange(sheet, MakeLocalRef(0, 0), MakeLocalRef(1, 1));
  ASSERT_TRUE(result);
  ASSERT_EQ(result.value().size(), 4u);
  EXPECT_EQ(result.value()[0].as_number(), 1.0);
  EXPECT_EQ(result.value()[1].as_number(), 2.0);
  EXPECT_EQ(result.value()[2].as_number(), 3.0);
  EXPECT_EQ(result.value()[3].as_number(), 4.0);
}

TEST(EvalContextExpandRange, ReversedEndpoints_Normalised) {
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::number(1.0));
  sheet.set_cell_value(1, 0, Value::number(2.0));
  sheet.set_cell_value(2, 0, Value::number(3.0));
  // A3:A1 describes the same rectangle as A1:A3.
  auto forward = ExpandRange(sheet, MakeLocalRef(0, 0), MakeLocalRef(2, 0));
  auto reversed = ExpandRange(sheet, MakeLocalRef(2, 0), MakeLocalRef(0, 0));
  ASSERT_TRUE(forward);
  ASSERT_TRUE(reversed);
  ASSERT_EQ(reversed.value().size(), forward.value().size());
  for (std::size_t i = 0; i < forward.value().size(); ++i) {
    EXPECT_EQ(reversed.value()[i].as_number(), forward.value()[i].as_number()) << "i=" << i;
  }
}

TEST(EvalContextExpandRange, BlankCellsBecomeBlank) {
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::number(1.0));
  // A2 is intentionally untouched.
  sheet.set_cell_value(2, 0, Value::number(3.0));
  const Value source_blank = sheet.resolve_cell_value(1, 0);
  EXPECT_TRUE(source_blank.is_blank());
  EXPECT_FALSE(source_blank.blank_projects_to_zero());
  auto result = ExpandRange(sheet, MakeLocalRef(0, 0), MakeLocalRef(2, 0));
  ASSERT_TRUE(result);
  ASSERT_EQ(result.value().size(), 3u);
  EXPECT_TRUE(result.value()[0].is_number());
  EXPECT_TRUE(result.value()[1].is_blank());
  EXPECT_TRUE(result.value()[1].blank_projects_to_zero());
  EXPECT_TRUE(result.value()[2].is_number());
}

TEST(EvalContextExpandRange, CrossSheetLhs_ReturnsRef) {
  Sheet sheet("Sheet1");
  parser::Reference lhs = MakeLocalRef(0, 0);
  lhs.sheet = std::string_view("Other");
  auto result = ExpandRange(sheet, lhs, MakeLocalRef(2, 0));
  ASSERT_FALSE(result);
  EXPECT_EQ(result.error(), ErrorCode::Ref);
}

TEST(EvalContextExpandRange, CrossSheetRhs_ReturnsRef) {
  Sheet sheet("Sheet1");
  parser::Reference rhs = MakeLocalRef(2, 0);
  rhs.sheet = std::string_view("Other");
  auto result = ExpandRange(sheet, MakeLocalRef(0, 0), rhs);
  ASSERT_FALSE(result);
  EXPECT_EQ(result.error(), ErrorCode::Ref);
}

TEST(EvalContextExpandRange, FullColumnEmptySheet_ReturnsEmpty) {
  // A whole-column reference on a sheet with no content clamps to an empty
  // expansion (no per-row work) rather than an error.
  Sheet sheet("Sheet1");
  parser::Reference lhs = MakeLocalRef(0, 0);
  lhs.is_full_col = true;
  parser::Reference rhs = MakeLocalRef(0, 0);
  rhs.is_full_col = true;
  std::uint32_t rows = 99;
  std::uint32_t cols = 99;
  static thread_local Arena arena;
  arena.reset();
  const eval::EvalContext ctx(sheet);
  auto result = ctx.expand_range(lhs, rhs, arena, eval::default_registry(), &rows, &cols);
  ASSERT_TRUE(result);
  EXPECT_TRUE(result.value().empty());
  EXPECT_EQ(rows, 0u);
  EXPECT_EQ(cols, 0u);
}

TEST(EvalContextExpandRange, FullColumnClampsToUsedRange) {
  // Column A holds values at rows 1..3; the whole-column reference expands
  // from row 0 (preserving positional origin) to the column's populated
  // extent (row 2, 0-based), yielding three cells.
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::number(1.0));
  sheet.set_cell_value(1, 0, Value::number(2.0));
  sheet.set_cell_value(2, 0, Value::number(3.0));
  parser::Reference lhs = MakeLocalRef(0, 0);
  lhs.is_full_col = true;
  parser::Reference rhs = MakeLocalRef(0, 0);
  rhs.is_full_col = true;
  std::uint32_t rows = 0;
  std::uint32_t cols = 0;
  static thread_local Arena arena;
  arena.reset();
  const eval::EvalContext ctx(sheet);
  auto result = ctx.expand_range(lhs, rhs, arena, eval::default_registry(), &rows, &cols);
  ASSERT_TRUE(result);
  ASSERT_EQ(result.value().size(), 3u);
  EXPECT_EQ(result.value()[0].as_number(), 1.0);
  EXPECT_EQ(result.value()[2].as_number(), 3.0);
  EXPECT_EQ(rows, 3u);
  EXPECT_EQ(cols, 1u);
}

TEST(EvalContextExpandRange, MultiColumnFullRangeClampsRows) {
  // `A:C` spans columns A..C over the sheet's populated row extent. B2 is
  // the deepest cell (0-based row 1), so the expansion is 2 rows * 3 cols.
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::number(1.0));   // A1
  sheet.set_cell_value(1, 1, Value::number(10.0));  // B2
  parser::Reference lhs = MakeLocalRef(0, 0);
  lhs.is_full_col = true;
  parser::Reference rhs = MakeLocalRef(0, 2);
  rhs.is_full_col = true;
  std::uint32_t rows = 0;
  std::uint32_t cols = 0;
  static thread_local Arena arena;
  arena.reset();
  const eval::EvalContext ctx(sheet);
  auto result = ctx.expand_range(lhs, rhs, arena, eval::default_registry(), &rows, &cols);
  ASSERT_TRUE(result);
  EXPECT_EQ(rows, 2u);
  EXPECT_EQ(cols, 3u);
  ASSERT_EQ(result.value().size(), 6u);
}

TEST(EvalContextExpandRange, FullRowClampsToUsedRange) {
  // Row 1 (0-based 0) holds A1 and C1; the whole-row reference expands from
  // column 0 to the row's populated column extent (C, 0-based 2).
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::number(1.0));    // A1
  sheet.set_cell_value(0, 2, Value::number(100.0));  // C1
  parser::Reference lhs = MakeLocalRef(0, 0);
  lhs.is_full_row = true;
  parser::Reference rhs = MakeLocalRef(0, 0);
  rhs.is_full_row = true;
  std::uint32_t rows = 0;
  std::uint32_t cols = 0;
  static thread_local Arena arena;
  arena.reset();
  const eval::EvalContext ctx(sheet);
  auto result = ctx.expand_range(lhs, rhs, arena, eval::default_registry(), &rows, &cols);
  ASSERT_TRUE(result);
  EXPECT_EQ(rows, 1u);
  EXPECT_EQ(cols, 3u);
  ASSERT_EQ(result.value().size(), 3u);
  EXPECT_EQ(result.value()[0].as_number(), 1.0);
  EXPECT_EQ(result.value()[2].as_number(), 100.0);
}

TEST(EvalContextExpandRange, MixedFullColRow_ReturnsValue) {
  // A whole-column endpoint paired with a whole-row endpoint has no bounded
  // rectangle and degrades to #VALUE!.
  Sheet sheet("Sheet1");
  parser::Reference lhs = MakeLocalRef(0, 0);
  lhs.is_full_col = true;
  parser::Reference rhs = MakeLocalRef(0, 0);
  rhs.is_full_row = true;
  auto result = ExpandRange(sheet, lhs, rhs);
  ASSERT_FALSE(result);
  EXPECT_EQ(result.error(), ErrorCode::Value);
}

TEST(EvalContextExpandRange, OutOfBoundsLhs_ReturnsRef) {
  Sheet sheet("Sheet1");
  auto result = ExpandRange(sheet, MakeLocalRef(Sheet::kMaxRows, 0), MakeLocalRef(0, 0));
  ASSERT_FALSE(result);
  EXPECT_EQ(result.error(), ErrorCode::Ref);
}

TEST(EvalContextExpandRange, OutOfBoundsRhs_ReturnsRef) {
  Sheet sheet("Sheet1");
  auto result = ExpandRange(sheet, MakeLocalRef(0, 0), MakeLocalRef(0, Sheet::kMaxCols));
  ASSERT_FALSE(result);
  EXPECT_EQ(result.error(), ErrorCode::Ref);
}

TEST(EvalContextExpandRange, LargeButValidRectangle_Reserves) {
  Sheet sheet("Sheet1");
  // Populate a 10x10 numeric grid so the probe cells are not blank. Values
  // encode (row, col) as `row * 10 + col` for easy ordering verification.
  for (std::uint32_t r = 0; r < 10; ++r) {
    for (std::uint32_t c = 0; c < 10; ++c) {
      sheet.set_cell_value(r, c, Value::number(static_cast<double>(r * 10 + c)));
    }
  }
  auto result = ExpandRange(sheet, MakeLocalRef(0, 0), MakeLocalRef(9, 9));
  ASSERT_TRUE(result);
  ASSERT_EQ(result.value().size(), 100u);
  // Row-major ordering probes: index = row * width + col, width = 10.
  EXPECT_EQ(result.value()[0].as_number(), 0.0);    // (0,0)
  EXPECT_EQ(result.value()[9].as_number(), 9.0);    // (0,9)
  EXPECT_EQ(result.value()[10].as_number(), 10.0);  // (1,0)
  EXPECT_EQ(result.value()[55].as_number(), 55.0);  // (5,5)
  EXPECT_EQ(result.value()[99].as_number(), 99.0);  // (9,9)
}

TEST(EvalContextExpandRange, RejectsHugeRectangle) {
  // The full grid is read down to its last filled row. 1,000 rows of it are
  // still more than one read takes, so the read is refused as `#CALC!` before
  // anything is reserved. An empty sheet has nothing to read.
  Sheet sheet("Sheet1");
  EXPECT_TRUE(ExpandRange(sheet, MakeLocalRef(0, 0), MakeLocalRef(Sheet::kMaxRows - 1, Sheet::kMaxCols - 1)));
  sheet.set_cell_value(999, 0, Value::number(1.0));
  parser::Reference lhs = MakeLocalRef(0, 0);
  parser::Reference rhs = MakeLocalRef(Sheet::kMaxRows - 1, Sheet::kMaxCols - 1);
  auto result = ExpandRange(sheet, lhs, rhs);
  ASSERT_FALSE(result);
  EXPECT_EQ(result.error(), ErrorCode::Calc);
}

TEST(EvalContextExpandRange, FormulaCellInRange_IsEvaluated) {
  Sheet sheet("Sheet1");
  sheet.set_cell_value(0, 0, Value::number(10.0));
  sheet.set_cell_formula(1, 0, "=A1+1");
  sheet.set_cell_value(2, 0, Value::number(20.0));
  EvalState state;
  static thread_local Arena arena;
  arena.reset();
  const eval::EvalContext ctx(sheet, state);
  auto result = ctx.expand_range(MakeLocalRef(0, 0), MakeLocalRef(2, 0), arena, eval::default_registry());
  ASSERT_TRUE(result);
  ASSERT_EQ(result.value().size(), 3u);
  EXPECT_EQ(result.value()[0].as_number(), 10.0);
  EXPECT_EQ(result.value()[1].as_number(), 11.0);
  EXPECT_EQ(result.value()[2].as_number(), 20.0);
}

}  // namespace
}  // namespace eval
}  // namespace formulon
