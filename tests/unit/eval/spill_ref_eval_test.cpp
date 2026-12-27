//
// Evaluator tests for the spilled-range `=A1#` operator.
//
// The parser produces `NodeKind::SpillRef`; `eval_node` resolves it via
// `Sheet::spill_region_at_anchor` and returns a `Value::Array`. Unlike
// SEQUENCE (which produces a Value::Array via `dispatch_array_result`),
// SpillRef reads an *already-committed* spill — these tests pre-seed the
// sheet's spill table directly and then evaluate the formula.

#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <vector>

#include "cell.h"
#include "eval/builtins.h"
#include "eval/eval_context.h"
#include "eval/eval_state.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "eval/tree_walker.h"
#include "excel_profile.h"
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

// Parses `src`, evaluates it under `ctx`, returns the resulting `Value`.
// Both arenas live on the caller's stack so any text / array payloads
// remain readable for assertions.
Value EvalUnder(std::string_view src, Arena* parse_arena, Arena* eval_arena, const EvalContext& ctx) {
  parser::Parser p(src, *parse_arena);
  parser::AstNode* root = p.parse();
  EXPECT_NE(root, nullptr);
  EXPECT_TRUE(p.errors().empty());
  if (root == nullptr) {
    return Value::error(ErrorCode::Name);
  }
  return evaluate(*root, *eval_arena, default_registry(), ctx);
}

TEST(SpillRefEval, ResolvesCommittedSpill) {
  // Pre-commit a 3x1 spill at A1 with cells [10, 20, 30]; `=A1#` should
  // return a Value::Array with the same shape and cells.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  std::vector<Value> cells{Value::number(10.0), Value::number(20.0), Value::number(30.0)};
  ASSERT_TRUE(sheet.commit_spill(0U, 0U, 3U, 1U, std::move(cells)));

  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);

  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=A1#", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_rows(), 3U);
  EXPECT_EQ(v.as_array_cols(), 1U);
  const Value* read_cells = v.as_array_cells();
  EXPECT_EQ(read_cells[0], Value::number(10.0));
  EXPECT_EQ(read_cells[1], Value::number(20.0));
  EXPECT_EQ(read_cells[2], Value::number(30.0));
}

TEST(SpillRefEval, NoSpillReturnsRef) {
  // No spill anchored at A1 -> `#REF!`. Mac Excel behaves this way: the `#`
  // operator only resolves to a real spill region; querying a cell that
  // never spilled is an explicit reference error.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);

  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=A1#", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

TEST(SpillRefEval, SumOverSpillRef) {
  // SUM consumes a SpillRef like any other range. Pre-commit [10, 20, 30]
  // at A1 and call `=SUM(A1#)`; result is 60.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  std::vector<Value> cells{Value::number(10.0), Value::number(20.0), Value::number(30.0)};
  ASSERT_TRUE(sheet.commit_spill(0U, 0U, 3U, 1U, std::move(cells)));

  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);

  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=SUM(A1#)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 60.0);
}

TEST(SpillRefEval, SpillRefArithmeticOnOneCellSpillsIsAScalar) {
  // A one-cell spill reference reads as that cell's value (Mac Excel 365: TYPE(C1#) = 1 for a 1x1 spill),
  // so `=A1#+B1#` over two one-cell spills is the scalar 50.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  ASSERT_TRUE(sheet.commit_spill(0U, 0U, 1U, 1U, std::vector<Value>{Value::number(42.0)}));
  ASSERT_TRUE(sheet.commit_spill(0U, 1U, 1U, 1U, std::vector<Value>{Value::number(8.0)}));

  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);

  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=A1#+B1#", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 50.0);
}

// ---------------------------------------------------------------------------
// Top-level array broadcasting (BinaryOp / UnaryOp)
// ---------------------------------------------------------------------------
//
// These pin the cellwise broadcast path through `eval_node`'s BinaryOp /
// UnaryOp dispatch. SpillRef is the most convenient way to introduce a
// Value::Array operand without needing to wire a recalc driver, but the
// behaviour exercised here is independent of the Array's source: any
// future array-producing builtin (FILTER, SORT, RANDARRAY) will go through
// the same code path.

TEST(SpillRefBroadcast, EqualShapeArraysAddCellwise) {
  // Two 3x1 spills added cellwise -> 3x1 Array of [11, 22, 33].
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  ASSERT_TRUE(sheet.commit_spill(0U, 0U, 3U, 1U,
                                 std::vector<Value>{Value::number(10.0), Value::number(20.0), Value::number(30.0)}));
  ASSERT_TRUE(sheet.commit_spill(0U, 1U, 3U, 1U,
                                 std::vector<Value>{Value::number(1.0), Value::number(2.0), Value::number(3.0)}));

  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);

  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=A1#+B1#", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 3U);
  ASSERT_EQ(v.as_array_cols(), 1U);
  const Value* cells = v.as_array_cells();
  EXPECT_EQ(cells[0].as_number(), 11.0);
  EXPECT_EQ(cells[1].as_number(), 22.0);
  EXPECT_EQ(cells[2].as_number(), 33.0);
}

TEST(SpillRefBroadcast, ScalarOnRightBroadcastsAcrossArray) {
  // `=A1#+1` -> 3x1 Array of [11, 21, 31]. Scalar RHS broadcasts.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  ASSERT_TRUE(sheet.commit_spill(0U, 0U, 3U, 1U,
                                 std::vector<Value>{Value::number(10.0), Value::number(20.0), Value::number(30.0)}));

  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);

  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=A1#+1", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 3U);
  ASSERT_EQ(v.as_array_cols(), 1U);
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 11.0);
  EXPECT_EQ(v.as_array_cells()[1].as_number(), 21.0);
  EXPECT_EQ(v.as_array_cells()[2].as_number(), 31.0);
}

TEST(SpillRefBroadcast, ScalarOnLeftBroadcastsAcrossArray) {
  // `=2*A1#` -> 3x1 Array of [20, 40, 60]. Scalar LHS broadcasts.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  ASSERT_TRUE(sheet.commit_spill(0U, 0U, 3U, 1U,
                                 std::vector<Value>{Value::number(10.0), Value::number(20.0), Value::number(30.0)}));

  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);

  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=2*A1#", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 3U);
  ASSERT_EQ(v.as_array_cols(), 1U);
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 20.0);
  EXPECT_EQ(v.as_array_cells()[1].as_number(), 40.0);
  EXPECT_EQ(v.as_array_cells()[2].as_number(), 60.0);
}

TEST(SpillRefBroadcast, ShapeMismatchPadsWithNA) {
  // 3x1 + 2x1: the row axis mismatches (both > 1), so Excel 365 broadcasting
  // extends to 3 rows and fills the shortfall cell with #N/A. Rows 0-1 are the
  // element sums (10+1, 20+2); row 2 is #N/A (B1# has no third row).
  //
  // This is a profile-common contract: array broadcasting is profile-independent
  // and Mac Excel 365 pads with #N/A exactly as Windows does (verified against
  // the oracle: `INDEX({1,2,3}+{1,2},1,3)` is #N/A on Mac too). The result is
  // asserted under both the Windows and Mac profiles.
  for (const bool mac : {false, true}) {
    Workbook wb = Workbook::create();
    Sheet& sheet = wb.sheet(0);
    ASSERT_TRUE(sheet.commit_spill(0U, 0U, 3U, 1U,
                                   std::vector<Value>{Value::number(10.0), Value::number(20.0), Value::number(30.0)}));
    ASSERT_TRUE(sheet.commit_spill(0U, 1U, 2U, 1U, std::vector<Value>{Value::number(1.0), Value::number(2.0)}));

    EvalState state;
    const EvalContext ctx = mac ? test::mac_context(wb, sheet, state) : test::win_context(wb, sheet, state);

    Arena parse_arena;
    Arena eval_arena;
    const Value v = EvalUnder("=A1#+B1#", &parse_arena, &eval_arena, ctx);
    ASSERT_TRUE(v.is_array()) << "profile mac=" << mac;
    ASSERT_EQ(v.as_array_rows(), 3U);
    ASSERT_EQ(v.as_array_cols(), 1U);
    EXPECT_EQ(v.as_array_cells()[0].as_number(), 11.0);
    EXPECT_EQ(v.as_array_cells()[1].as_number(), 22.0);
    ASSERT_TRUE(v.as_array_cells()[2].is_error());
    EXPECT_EQ(v.as_array_cells()[2].as_error(), ErrorCode::NA);
  }
}

TEST(SpillRefBroadcast, UnaryMinusBroadcastsAcrossArray) {
  // `=-A1#` -> 3x1 Array of [-10, -20, -30]. Top-level UnaryOp dispatch
  // routes through broadcast_unary when the operand is a Value::Array.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  ASSERT_TRUE(sheet.commit_spill(0U, 0U, 3U, 1U,
                                 std::vector<Value>{Value::number(10.0), Value::number(20.0), Value::number(30.0)}));

  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);

  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=-A1#", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 3U);
  ASSERT_EQ(v.as_array_cols(), 1U);
  EXPECT_EQ(v.as_array_cells()[0].as_number(), -10.0);
  EXPECT_EQ(v.as_array_cells()[1].as_number(), -20.0);
  EXPECT_EQ(v.as_array_cells()[2].as_number(), -30.0);
}

TEST(SpillRefBroadcast, ConcatBroadcastsAcrossArray) {
  // `=A1#&"!"` -> 2x1 Array of ["10!", "20!"]. The `&` concat operator
  // broadcasts through the same per-cell helper.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  ASSERT_TRUE(sheet.commit_spill(0U, 0U, 2U, 1U, std::vector<Value>{Value::number(10.0), Value::number(20.0)}));

  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);

  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=A1#&\"!\"", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 2U);
  ASSERT_EQ(v.as_array_cols(), 1U);
  EXPECT_EQ(v.as_array_cells()[0].as_text(), "10!");
  EXPECT_EQ(v.as_array_cells()[1].as_text(), "20!");
}

TEST(SpillRefBroadcast, ComparisonBroadcastsAcrossArray) {
  // `=A1#>15` -> 3x1 Array of [FALSE, TRUE, TRUE]. Relational operators
  // broadcast cellwise through apply_comparison.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  ASSERT_TRUE(sheet.commit_spill(0U, 0U, 3U, 1U,
                                 std::vector<Value>{Value::number(10.0), Value::number(20.0), Value::number(30.0)}));

  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);

  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=A1#>15", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 3U);
  ASSERT_EQ(v.as_array_cols(), 1U);
  EXPECT_EQ(v.as_array_cells()[0].as_boolean(), false);
  EXPECT_EQ(v.as_array_cells()[1].as_boolean(), true);
  EXPECT_EQ(v.as_array_cells()[2].as_boolean(), true);
}

TEST(SpillRefBroadcast, PerCellErrorPropagatesPerCell) {
  // A spill region containing a #DIV/0! cell propagates that error in just
  // the corresponding output cell, not the entire array. The remaining
  // cells compute normally. Mac Excel's behaviour: per-cell error transit.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  ASSERT_TRUE(sheet.commit_spill(
      0U, 0U, 3U, 1U, std::vector<Value>{Value::number(10.0), Value::error(ErrorCode::Div0), Value::number(30.0)}));

  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);

  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=A1#+1", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 3U);
  ASSERT_EQ(v.as_array_cols(), 1U);
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 11.0);
  ASSERT_TRUE(v.as_array_cells()[1].is_error());
  EXPECT_EQ(v.as_array_cells()[1].as_error(), ErrorCode::Div0);
  EXPECT_EQ(v.as_array_cells()[2].as_number(), 31.0);
}

TEST(SpillRefBroadcast, ArrayMinusArrayBroadcastsViaSubtraction) {
  // Combined sanity check: subtraction operator over two equal-shape arrays.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  ASSERT_TRUE(sheet.commit_spill(0U, 0U, 2U, 1U, std::vector<Value>{Value::number(100.0), Value::number(50.0)}));
  ASSERT_TRUE(sheet.commit_spill(0U, 1U, 2U, 1U, std::vector<Value>{Value::number(40.0), Value::number(20.0)}));

  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);

  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=A1#-B1#", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 60.0);
  EXPECT_EQ(v.as_array_cells()[1].as_number(), 30.0);
}

TEST(SpillRefEval, SpillRefAnchorOnPhantomReturnsRef) {
  // Pre-commit a 3x1 spill at A1; the cells at A2 / A3 are phantoms of the
  // anchor. `=A2#` queries a phantom address (not the anchor) and must
  // return `#REF!` because only anchors carry the spill region.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  std::vector<Value> cells{Value::number(10.0), Value::number(20.0), Value::number(30.0)};
  ASSERT_TRUE(sheet.commit_spill(0U, 0U, 3U, 1U, std::move(cells)));

  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);

  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=A2#", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

TEST(SpillRefEval, UnboundContextReturnsName) {
  // Without a current sheet bound to the EvalContext there is nothing to
  // query; SpillRef surfaces `#NAME?` to mirror the corresponding Ref
  // resolution path.
  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=A1#", &parse_arena, &eval_arena, test::mac_context());
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Name);
}

TEST(SpillRefEval, QualifiedSpillRef) {
  // `=Sheet2!A1#` resolves the anchor against Sheet2's spill table even
  // though the EvalContext's `current_sheet_` is Sheet1.
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");
  Sheet& s1 = wb.sheet(0);
  Sheet& s2 = wb.sheet(1);
  ASSERT_TRUE(s2.commit_spill(0U, 0U, 2U, 1U, std::vector<Value>{Value::number(7.0), Value::number(11.0)}));

  EvalState state;
  const EvalContext ctx = test::mac_context(wb, s1, state);

  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=Sheet2!A1#", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_rows(), 2U);
  EXPECT_EQ(v.as_array_cols(), 1U);
  EXPECT_EQ(v.as_array_cells()[0], Value::number(7.0));
  EXPECT_EQ(v.as_array_cells()[1], Value::number(11.0));
}

// ---------------------------------------------------------------------------
// LET passthrough
// ---------------------------------------------------------------------------
//
// `is_range_shaped_ast` now includes SpillRef, so a LET-bound SpillRef
// preserves its range provenance when consumed by range-aware callers
// (SUM, AVERAGE, COUNTIF, lookups). The companion fix in
// `resolve_range_arg` lets non-aggregator consumers expand the spill into
// their own row-major buffer.

TEST(SpillRefLet, SumOverLetBoundSpill) {
  // `=LET(s, A1#, SUM(s))` -> 60. The aggregator dispatcher's existing
  // SpillRef branch fires after LET passthrough substitutes the SpillRef
  // AST for the NameRef.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  ASSERT_TRUE(sheet.commit_spill(0U, 0U, 3U, 1U,
                                 std::vector<Value>{Value::number(10.0), Value::number(20.0), Value::number(30.0)}));

  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);

  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=LET(s, A1#, SUM(s))", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 60.0);
}

TEST(SpillRefLet, BroadcastOverLetBoundSpill) {
  // `=LET(s, A1#, s+1)` -> 3x1 Array of [11, 21, 31]. The BinaryOp eager
  // path sees the NameRef return a Value::Array (the bound spill region's
  // cells) and routes through broadcast_binop.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  ASSERT_TRUE(sheet.commit_spill(0U, 0U, 3U, 1U,
                                 std::vector<Value>{Value::number(10.0), Value::number(20.0), Value::number(30.0)}));

  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);

  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=LET(s, A1#, s+1)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 3U);
  ASSERT_EQ(v.as_array_cols(), 1U);
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 11.0);
  EXPECT_EQ(v.as_array_cells()[1].as_number(), 21.0);
  EXPECT_EQ(v.as_array_cells()[2].as_number(), 31.0);
}

TEST(SpillRefLet, CountIfOverLetBoundSpill) {
  // COUNTIF goes through `resolve_range_arg`, which now has its own
  // SpillRef branch. Pre-commit a 4-cell spill with two values >= 20 and
  // verify COUNTIF resolves the binding through the new branch.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  ASSERT_TRUE(sheet.commit_spill(
      0U, 0U, 4U, 1U,
      std::vector<Value>{Value::number(5.0), Value::number(20.0), Value::number(30.0), Value::number(15.0)}));

  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);

  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=LET(s, A1#, COUNTIF(s, \">=20\"))", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(SpillRefLet, TransitiveLetBindingPreservesShape) {
  // `=LET(s, A1#, t, s, SUM(t))` -> 60. The NameRef-on-NameRef transitivity
  // in LetBinding's `expr_for_binding` lookup propagates the SpillRef AST
  // through `t`'s binding so SUM still sees a range.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  ASSERT_TRUE(sheet.commit_spill(0U, 0U, 3U, 1U,
                                 std::vector<Value>{Value::number(10.0), Value::number(20.0), Value::number(30.0)}));

  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);

  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=LET(s, A1#, t, s, SUM(t))", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 60.0);
}

// ---------------------------------------------------------------------------
// `_xlfn.ANCHORARRAY(ref)` — the OOXML internal encoding of `ref#`.
// `strip_future_prefix` reduces the call name to bare `ANCHORARRAY` before
// dispatch, so these tests parse both spellings and expect the same result.
// ---------------------------------------------------------------------------

TEST(AnchorArrayLazy, RefOverCommittedSpill) {
  // Pre-commit a 3x1 spill at A1; `_xlfn.ANCHORARRAY(A1)` must return the
  // same Value::Array shape and cells as the postfix-`#` SpillRef branch.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  std::vector<Value> cells{Value::number(10.0), Value::number(20.0), Value::number(30.0)};
  ASSERT_TRUE(sheet.commit_spill(0U, 0U, 3U, 1U, std::move(cells)));

  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);

  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=_xlfn.ANCHORARRAY(A1)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_rows(), 3U);
  EXPECT_EQ(v.as_array_cols(), 1U);
  const Value* read_cells = v.as_array_cells();
  EXPECT_EQ(read_cells[0].as_number(), 10.0);
  EXPECT_EQ(read_cells[1].as_number(), 20.0);
  EXPECT_EQ(read_cells[2].as_number(), 30.0);
}

TEST(AnchorArrayLazy, BareNameWithoutXlfnPrefix) {
  // Plain `ANCHORARRAY(A1)` should dispatch identically — the registry
  // entry is name-canonicalised, and bare callers (e.g. user-typed
  // formulas) must work the same as the OOXML-encoded `_xlfn.` form.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  ASSERT_TRUE(sheet.commit_spill(0U, 0U, 1U, 1U, std::vector<Value>{Value::number(7.0)}));

  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);

  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=ANCHORARRAY(A1)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_rows(), 1U);
  EXPECT_EQ(v.as_array_cols(), 1U);
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 7.0);
}

TEST(AnchorArrayLazy, NoSpillReturnsRef) {
  // No spill anchored at A1 -> #REF!. Same surface as `=A1#` against an
  // un-spilled cell; the IronCalc spill_operator suite's E2 / E4 / E6
  // cases hit this exact path.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);

  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=_xlfn.ANCHORARRAY(A1)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

TEST(AnchorArrayLazy, SumOverAnchorArray) {
  // SUM consumes the resulting Value::Array like any other range-shaped
  // arg, so `=SUM(_xlfn.ANCHORARRAY(A1))` over [10, 20, 30] is 60. This
  // is the same shape as `=SUM(A1#)`.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  ASSERT_TRUE(sheet.commit_spill(0U, 0U, 3U, 1U,
                                 std::vector<Value>{Value::number(10.0), Value::number(20.0), Value::number(30.0)}));

  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);

  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=SUM(_xlfn.ANCHORARRAY(A1))", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 60.0);
}

TEST(AnchorArrayLazy, RowsColumnsOverAnchorArrayUseSpillShape) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  ASSERT_TRUE(sheet.commit_spill(0U, 0U, 3U, 2U,
                                 std::vector<Value>{Value::number(1.0), Value::number(2.0), Value::number(3.0),
                                                    Value::number(4.0), Value::number(5.0), Value::number(6.0)}));

  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);

  Arena rows_parse_arena;
  Arena rows_eval_arena;
  const Value rows = EvalUnder("=ROWS(_xlfn.ANCHORARRAY(A1))", &rows_parse_arena, &rows_eval_arena, ctx);
  ASSERT_TRUE(rows.is_number()) << rows.debug_to_string();
  EXPECT_EQ(rows.as_number(), 3.0);

  Arena cols_parse_arena;
  Arena cols_eval_arena;
  const Value cols = EvalUnder("=COLUMNS(_xlfn.ANCHORARRAY(A1))", &cols_parse_arena, &cols_eval_arena, ctx);
  ASSERT_TRUE(cols.is_number()) << cols.debug_to_string();
  EXPECT_EQ(cols.as_number(), 2.0);
}

TEST(AnchorArrayLazy, SumOverSequenceCallFlattens) {
  // The eager dispatcher's generic Array-result flatten kicks in here:
  // SEQUENCE returns a Value::Array, which the fallback unpacks row-major
  // before calling SUM's impl. Mac Excel returns 6 for `=SUM(SEQUENCE(3))`
  // (1+2+3); the same fix that lets `SUM(_xlfn.ANCHORARRAY(A1))` work also
  // covers any other lazy builtin that returns an Array.
  Arena parse_arena;
  Arena eval_arena;
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);
  const Value v = EvalUnder("=SUM(SEQUENCE(3))", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 6.0);
}

TEST(AnchorArrayLazy, NestedOffsetCallResolvesAnchor) {
  // `_xlfn.ANCHORARRAY(OFFSET(A1, 1, 1))` should resolve OFFSET to its
  // top-left rectangle (B2) and look up the spill anchored there. This
  // covers the IronCalc `I2` case (`=SUM(_xlfn.ANCHORARRAY(OFFSET(A1,1,1)))`)
  // which the plain Ref shape does not exercise.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  ASSERT_TRUE(sheet.commit_spill(
      1U, 1U, 4U, 1U,
      std::vector<Value>{Value::number(12.0), Value::number(24.0), Value::number(34.0), Value::number(1245.0)}));

  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);

  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=SUM(_xlfn.ANCHORARRAY(OFFSET(A1, 1, 1)))", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 1315.0);
}

TEST(AnchorArrayLazy, WrongArityIsValueError) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);

  Arena parse_arena;
  Arena eval_arena;
  const Value zero = EvalUnder("=_xlfn.ANCHORARRAY()", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(zero.is_error());
  EXPECT_EQ(zero.as_error(), ErrorCode::Value);

  Arena parse_arena2;
  Arena eval_arena2;
  const Value two = EvalUnder("=_xlfn.ANCHORARRAY(A1, B2)", &parse_arena2, &eval_arena2, ctx);
  ASSERT_TRUE(two.is_error());
  EXPECT_EQ(two.as_error(), ErrorCode::Value);
}

TEST(AnchorArrayLazy, NonReferenceArgIsValueError) {
  // A literal arg has no anchor cell to look up; mirrors Excel's
  // `=_xlfn.ANCHORARRAY(1)` -> #VALUE!.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);

  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=_xlfn.ANCHORARRAY(1)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(SpillRefEval, CollapsedAnchorAnswersRef) {
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);

  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalUnder("=SUM(#REF!#)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Ref);
}

// A spill whose first element is a number and whose others are errors, as `=M3:M6` over
// {2; ="a"+1; ="a"+1; =R1C1(1)} gives: {2; #VALUE!; #VALUE!; #NAME?}. `probe` in A1 reads it as `Y3#`.
std::vector<Value> SpillOfErrorElements(std::string_view probe, std::string* first_text = nullptr) {
  Workbook wb = Workbook::create_for_profile(mac_365_ja_jp_profile());
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(2, 12, Value::number(2.0));
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 3U, 12U, "=\"a\"+1")));
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 4U, 12U, "=\"a\"+1")));
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 5U, 12U, "=NOSUCHNAME(1)")));
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 2U, 24U, "=M3:M6")));
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, std::string(probe))));
  EXPECT_TRUE(static_cast<bool>(wb.recalc_full(default_registry())));
  std::vector<Value> out;
  for (std::uint32_t row = 0; row < 4U; ++row) {
    const Value v = sheet.resolve_cell_value(row, 0U);
    if (row == 0U && first_text != nullptr) {
      *first_text = v.is_text() ? std::string(v.as_text()) : std::string("<not text>");
    }
    out.push_back(v.is_text() ? Value::blank() : v);
  }
  return out;
}

std::string TextAt(std::string_view probe) {
  std::string text;
  (void)SpillOfErrorElements(probe, &text);
  return text;
}

void ExpectErrorTail(std::string_view probe) {
  const std::vector<Value> cells = SpillOfErrorElements(probe);
  ASSERT_TRUE(cells[1].is_error());
  EXPECT_EQ(cells[1].as_error(), ErrorCode::Value);
  ASSERT_TRUE(cells[2].is_error());
  EXPECT_EQ(cells[2].as_error(), ErrorCode::Value);
  ASSERT_TRUE(cells[3].is_error());
  EXPECT_EQ(cells[3].as_error(), ErrorCode::Name);
}

// A scalar text parameter given the spill lifts over it: the number element is formatted, the errors pass.
TEST(SpillErrorElementArgs, TextValueLiftsOverTheSpill) {
  EXPECT_EQ(TextAt("=TEXT(Y3#,1)"), "1");
  ExpectErrorTail("=TEXT(Y3#,1)");
}

TEST(SpillErrorElementArgs, TextFormatLiftsOverTheSpill) {
  EXPECT_EQ(TextAt("=TEXT(1,Y3#)"), "2");
  ExpectErrorTail("=TEXT(1,Y3#)");
}

TEST(SpillErrorElementArgs, RegexReplaceTextLiftsOverTheSpill) {
  EXPECT_EQ(TextAt("=REGEXREPLACE(Y3#,1,1)"), "2");
  ExpectErrorTail("=REGEXREPLACE(Y3#,1,1)");
}

TEST(SpillErrorElementArgs, DatestringLiftsOverTheSpill) {
  EXPECT_EQ(TextAt("=DATESTRING(Y3#)"), "\u660e\u6cbb33\u5e7401\u670802\u65e5");
  ExpectErrorTail("=DATESTRING(Y3#)");
}

// ARRAYTOTEXT reads the whole spill as one array, errors spelled in place.
TEST(SpillErrorElementArgs, ArrayToTextSpellsErrorElements) {
  EXPECT_EQ(TextAt("=ARRAYTOTEXT(Y3#)"), "2, #VALUE!, #VALUE!, #NAME?");
}

// A spelling of a cell value for comparing against a capture: text quoted, errors and booleans as Excel shows them.
std::string Spell(const Value& v) {
  if (v.is_text()) {
    return "\"" + std::string(v.as_text()) + "\"";
  }
  if (v.is_boolean()) {
    return v.as_boolean() ? "TRUE" : "FALSE";
  }
  if (v.is_error()) {
    switch (v.as_error()) {
      case ErrorCode::Div0:
        return "#DIV/0!";
      case ErrorCode::Value:
        return "#VALUE!";
      case ErrorCode::Ref:
        return "#REF!";
      case ErrorCode::Name:
        return "#NAME?";
      case ErrorCode::Num:
        return "#NUM!";
      case ErrorCode::NA:
        return "#N/A";
      case ErrorCode::Calc:
        return "#CALC!";
      default:
        return "#other";
    }
  }
  if (v.is_number()) {
    std::string text = std::to_string(v.as_number());
    text.erase(text.find_last_not_of('0') + 1U);
    if (!text.empty() && text.back() == '.') {
      text.pop_back();
    }
    return text;
  }
  return "<blank>";
}

// A value parameter given the spill lifts the call over it: a 4x1 result whose first element is the call on 2, whose
// received rich #VALUE! (GROUPBY's) takes the call's id and whose plain #VALUE! and #NAME? pass through. Captures:
// lazy_positions.xlsx, where a #CALC! anchor is saved with #VALUE! as its cell value. `anchor_sub`, when not 0, is
// the subType the first element's own call saves it with.
TEST(SpillErrorElementArgs, ValueParametersLiftOverTheSpill) {
  struct Row {
    const char* probe;
    const char* first;
    std::uint32_t iftab;
    std::uint32_t anchor_sub = 0U;
  };
  const Row rows[] = {
      {"=AGGREGATE(Y3#,1,1)", "#VALUE!", 485U},
      {"=AGGREGATE(1,Y3#,1)", "#VALUE!", 485U},
      {"=SUBTOTAL(Y3#,AZ1)", "0", 344U},
      {"=RANK(Y3#,AZ1)", "#N/A", 216U},
      {"=RANK.AVG(Y3#,AZ1)", "#N/A", 508U},
      {"=RANK.EQ(Y3#,AZ1)", "#N/A", 509U},
      {"=RANK(AZ1,AZ1,Y3#)", "#N/A", 216U},
      {"=RANK.AVG(AZ1,AZ1,Y3#)", "#N/A", 508U},
      {"=RANK.EQ(AZ1,AZ1,Y3#)", "#N/A", 509U},
      {"=Z.TEST(1,Y3#)", "#DIV/0!", 542U},
      {"=ZTEST(1,Y3#)", "#DIV/0!", 324U},
      {"=Z.TEST(1,1,Y3#)", "#DIV/0!", 542U},
      {"=ZTEST(1,1,Y3#)", "#DIV/0!", 324U},
      {"=MAKEARRAY(Y3#,1,1)", "#VALUE!", 641U},
      {"=MAKEARRAY(1,Y3#,1)", "#VALUE!", 641U},
      {"=ARRAYTOTEXT(1,Y3#)", "#VALUE!", 648U},
      {"=REGEXEXTRACT(1,Y3#)", "#N/A", 678U},
      {"=REGEXEXTRACT(1,1,Y3#)", "#VALUE!", 678U},
      {"=REGEXEXTRACT(1,1,1,Y3#)", "#VALUE!", 678U},
      {"=REGEXREPLACE(1,Y3#,1)", "\"1\"", 677U},
      {"=REGEXREPLACE(1,1,Y3#)", "\"2\"", 677U},
      {"=REGEXREPLACE(1,1,1,Y3#)", "\"1\"", 677U},
      {"=REGEXREPLACE(1,1,1,1,Y3#)", "#VALUE!", 677U},
      {"=REGEXTEST(1,Y3#)", "FALSE", 676U},
      {"=REGEXTEST(1,1,Y3#)", "#VALUE!", 676U},
      {"=TEXTJOIN(1,Y3#,1)", "\"1\"", 605U},
      {"=TEXTSPLIT(Y3#,1)", "\"2\"", 625U},
      {"=TEXTSPLIT(1,1,1,Y3#)", "#CALC!", 625U},
      {"=TEXTSPLIT(1,1,1,1,Y3#)", "#VALUE!", 625U},
      {"=TRIMRANGE(1,Y3#)", "1", 679U},
      {"=TRIMRANGE(1,1,Y3#)", "1", 679U},
      {"=EXPAND(1,Y3#)", "1", 659U},
      {"=EXPAND(1,1,Y3#)", "1", 659U},
      {"=UNIQUE(1,Y3#)", "1", 616U},
      {"=UNIQUE(1,1,Y3#)", "1", 616U},
      {"=TOCOL(1,Y3#)", "1", 650U},
      {"=TOCOL(1,1,Y3#)", "1", 650U},
      {"=TOROW(1,Y3#)", "1", 651U},
      {"=TOROW(1,1,Y3#)", "1", 651U},
      {"=WRAPCOLS(1,Y3#)", "1", 652U},
      {"=WRAPROWS(1,Y3#)", "1", 634U},
      {"=SORT(1,1,1,Y3#)", "1", 615U},
      {"=SORTBY(1,1,Y3#)", "#VALUE!", 630U},
      {"=SORTBY(1,1,1,1,Y3#)", "#VALUE!", 630U},
      {"=CELL(Y3#)", "#VALUE!", 125U},
      {"=FORECAST.ETS(1,1,1,Y3#)", "#DIV/0!", 598U},
      {"=FORECAST.ETS(1,1,1,1,Y3#)", "#NUM!", 598U},
      {"=FORECAST.ETS(1,1,1,1,1,Y3#)", "#DIV/0!", 598U},
      {"=FORECAST.ETS.CONFINT(1,1,1,Y3#)", "#NUM!", 599U},
      {"=FORECAST.ETS.CONFINT(1,1,1,1,Y3#)", "#NUM!", 599U},
      {"=FORECAST.ETS.CONFINT(1,1,1,1,1,Y3#)", "#NUM!", 599U},
      {"=FORECAST.ETS.CONFINT(1,1,1,1,1,1,Y3#)", "#NUM!", 599U},
      {"=FORECAST.ETS.SEASONALITY(1,1,Y3#)", "#NUM!", 600U},
      {"=FORECAST.ETS.SEASONALITY(1,1,1,Y3#)", "#DIV/0!", 600U},
      {"=FORECAST.ETS.STAT(1,1,Y3#)", "#DIV/0!", 602U},
      {"=FORECAST.ETS.STAT(1,1,1,Y3#)", "#DIV/0!", 602U},
      {"=FORECAST.ETS.STAT(1,1,1,1,Y3#)", "#NUM!", 602U},
      {"=FORECAST.ETS.STAT(1,1,1,1,1,Y3#)", "#DIV/0!", 602U},
      {"=PROB(1,1,Y3#)", "0", 317U},
      {"=PROB(1,1,1,Y3#)", "1", 317U},
      {"=T.TEST(1,1,Y3#,1)", "#DIV/0!", 541U},
      {"=T.TEST(1,1,1,Y3#)", "#DIV/0!", 541U},
      {"=TTEST(1,1,Y3#,1)", "#DIV/0!", 316U},
      {"=TTEST(1,1,1,Y3#)", "#DIV/0!", 316U},
      {"=XMATCH(1,1,Y3#)", "1", 628U},
      {"=XMATCH(1,1,1,Y3#)", "1", 628U},
      {"=XLOOKUP(1,1,1,1,Y3#)", "1", 629U},
      {"=XLOOKUP(1,1,1,1,1,Y3#)", "1", 629U},
      {"=GETPIVOTDATA(1,1,Y3#)", "#REF!", 358U},
      {"=GETPIVOTDATA(1,1,1,1,Y3#,1)", "#REF!", 358U},
      {"=GROUPBY(1,1,1,Y3#)", "#VALUE!", 666U, 37U},
      {"=GROUPBY(1,1,1,1,Y3#)", "#VALUE!", 666U, 37U},
      {"=GROUPBY(1,1,1,1,1,1,1,Y3#)", "#VALUE!", 666U, 37U},
      {"=PIVOTBY(1,1,1,1,Y3#)", "#VALUE!", 667U, 37U},
      {"=PIVOTBY(1,1,1,1,1,Y3#)", "#VALUE!", 667U, 37U},
      {"=PIVOTBY(1,1,1,1,1,1,1,Y3#)", "#VALUE!", 667U, 37U},
      {"=PIVOTBY(1,1,1,1,1,1,1,1,1,1,Y3#)", "#VALUE!", 667U, 37U},
  };
  for (const Row& row : rows) {
    SCOPED_TRACE(row.probe);
    Workbook wb = Workbook::create_for_profile(mac_365_ja_jp_profile());
    Sheet& sheet = wb.sheet(0);
    for (std::uint32_t r = 0; r < 3U; ++r) {
      sheet.set_cell_value(r, 7U, Value::number(r + 1.0));
      sheet.set_cell_value(r, 8U, Value::number(10.0 * (r + 1.0)));
    }
    sheet.set_cell_value(2, 12, Value::number(2.0));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 3U, 12U, "=GROUPBY(H1:H3,I1:I3,1)")));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 4U, 12U, "=\"a\"+1")));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 5U, 12U, "=NOSUCHNAME(1)")));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 2U, 24U, "=M3:M6")));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, row.probe)));
    ASSERT_TRUE(static_cast<bool>(wb.ensure_calculated(default_registry())));
    EXPECT_EQ(Spell(sheet.resolve_cell_value(0U, 0U)), row.first);
    EXPECT_EQ(Spell(sheet.resolve_cell_value(1U, 0U)), "#VALUE!");
    EXPECT_EQ(Spell(sheet.resolve_cell_value(2U, 0U)), "#VALUE!");
    EXPECT_EQ(Spell(sheet.resolve_cell_value(3U, 0U)), "#NAME?");
    EXPECT_TRUE(sheet.resolve_cell_value(4U, 0U).is_blank());
    const std::optional<CellErrorDetail> stamped = sheet.spill_element_detail_at(1U, 0U);
    EXPECT_EQ(stamped.has_value() ? stamped->iftab : 0U, row.iftab);
    if (row.anchor_sub != 0U) {
      const std::optional<CellErrorDetail> anchor = sheet.error_detail_at(0U, 0U);
      ASSERT_TRUE(anchor.has_value());
      EXPECT_EQ(anchor->shape, CellErrorDetail::Shape::kSubType);
      EXPECT_EQ(anchor->sub_type, row.anchor_sub);
    }
    // The plain element is saved plain: no detail an earlier element's call noted reaches it.
    EXPECT_FALSE(sheet.spill_element_detail_at(2U, 0U).has_value());
  }
}

// Sets up the GROUPBY / PIVOTBY error sheet: C5 holds GROUPBY's rich #VALUE!, P2 a plain #N/A, J1:J3 = 1,2,4,
// K1:K2 = 2,3, Y3 spills {2; rich #VALUE!; plain #VALUE!; #NAME?} and BM1 spills three plain #VALUE!.
void SetUpGroupbyErrorSheet(Workbook* wb) {
  Sheet& sheet = wb->sheet(0);
  for (std::uint32_t r = 0; r < 3U; ++r) {
    sheet.set_cell_value(r, 51U, Value::number(r + 1.0));
    sheet.set_cell_value(r, 52U, Value::number(10.0 * (r + 1.0)));
    sheet.set_cell_value(r, 7U, Value::number(r + 1.0));
    sheet.set_cell_value(r, 8U, Value::number(10.0 * (r + 1.0)));
  }
  sheet.set_cell_value(0U, 9U, Value::number(1.0));
  sheet.set_cell_value(1U, 9U, Value::number(2.0));
  sheet.set_cell_value(2U, 9U, Value::number(4.0));
  sheet.set_cell_value(0U, 10U, Value::number(2.0));
  sheet.set_cell_value(1U, 10U, Value::number(3.0));
  sheet.set_cell_value(2U, 12U, Value::number(2.0));
  const struct {
    std::uint32_t row, col;
    const char* formula;
  } setup[] = {
      {4U, 2U, "=GROUPBY(AZ1:AZ3,BA1:BA3,1)"},
      {1U, 15U, "=NA()"},
      {3U, 12U, "=GROUPBY(H1:H3,I1:I3,1)"},
      {4U, 12U, "=\"a\"+1"},
      {5U, 12U, "=NOSUCHFN()"},
      {2U, 24U, "=M3:M6"},
      {0U, 62U, "=\"a\"+1"},
      {1U, 62U, "=\"a\"+1"},
      {2U, 62U, "=\"a\"+1"},
      {0U, 64U, "=BK1:BK3"},
  };
  for (const auto& cell : setup) {
    ASSERT_TRUE(static_cast<bool>(wb->set_cell_formula(0U, cell.row, cell.col, cell.formula)));
  }
}

// One-cell errors in GROUPBY and PIVOTBY: the values, function, settings and filter arguments are read in argument
// order and the first error answers, ahead of the key fields and of every argument's own validation; a received rich
// error takes the call's id. A key-field error never answers here: the function check (sub-type 37) or a later error
// does. Measured on Mac Excel 16.118 ja-JP.
TEST(SpillErrorElementArgs, GroupbyAndPivotbyOneCellErrorArguments) {
  struct Row {
    const char* probe;
    const char* shown;
    std::uint32_t iftab;     // the call's id on the received error
    std::uint32_t sub_type;  // the call's own #VALUE! sub-type
    bool plain;              // saved with no detail
  };
  constexpr bool kPlain = true;
  const Row rows[] = {
      {"=GROUPBY(C5,1,1)", "#VALUE!", 0U, 37U, false},
      {"=GROUPBY(1,1,C5)", "#VALUE!", 666U, 0U, false},
      {"=GROUPBY(1,1,1,C5)", "#VALUE!", 666U, 0U, false},
      {"=GROUPBY(1,1,1,1,C5)", "#VALUE!", 666U, 0U, false},
      {"=GROUPBY(1,1,1,1,1,C5)", "#VALUE!", 666U, 0U, false},
      {"=GROUPBY(1,1,1,1,1,1,C5)", "#VALUE!", 666U, 0U, false},
      {"=GROUPBY(1,1,SUM,C5)", "#VALUE!", 666U, 0U, false},
      {"=GROUPBY(J1:J3,J1:J3,SUM,,,C5)", "#VALUE!", 666U, 0U, false},
      {"=GROUPBY(1,1,P2,C5)", "#N/A", 0U, 0U, kPlain},
      {"=GROUPBY(1,1,C5,P2)", "#VALUE!", 666U, 0U, false},
      {"=GROUPBY(1,1,P2,1,C5)", "#N/A", 0U, 0U, kPlain},
      {"=GROUPBY(1,1,P2,1,1,C5)", "#N/A", 0U, 0U, kPlain},
      {"=GROUPBY(1,1,P2,1,1,1,1,C5)", "#N/A", 0U, 0U, kPlain},
      {"=GROUPBY(1,1,C5,1,1,1,1,P2)", "#VALUE!", 666U, 0U, false},
      {"=GROUPBY(1,1,1,P2,C5)", "#N/A", 0U, 0U, kPlain},
      {"=GROUPBY(1,1,1,C5,P2)", "#VALUE!", 666U, 0U, false},
      {"=GROUPBY(1,1,1,1,1,1,C5,P2)", "#VALUE!", 666U, 0U, false},
      {"=GROUPBY(1,1,1,1,1,1,P2,C5)", "#N/A", 0U, 0U, kPlain},
      {"=GROUPBY(1,1,C5,1,1,1,P2)", "#VALUE!", 666U, 0U, false},
      {"=GROUPBY(1,1,P2,1,1,1,C5)", "#N/A", 0U, 0U, kPlain},
      {"=GROUPBY(1,P2,C5)", "#N/A", 0U, 0U, kPlain},
      {"=GROUPBY(1,C5,P2)", "#VALUE!", 666U, 0U, false},
      {"=GROUPBY(1,P2,1,C5)", "#N/A", 0U, 0U, kPlain},
      {"=GROUPBY(C5,1,1,P2)", "#N/A", 0U, 0U, kPlain},
      {"=GROUPBY(P2,1,1,C5)", "#VALUE!", 666U, 0U, false},
      {"=GROUPBY(C5,1,P2)", "#N/A", 0U, 0U, kPlain},
      {"=GROUPBY(P2,1,C5)", "#VALUE!", 666U, 0U, false},
      {"=GROUPBY(C5,P2,1)", "#N/A", 0U, 0U, kPlain},
      {"=GROUPBY(P2,C5,1)", "#VALUE!", 666U, 0U, false},
      {"=PIVOTBY(C5,1,1,1)", "#VALUE!", 0U, 37U, false},
      {"=PIVOTBY(1,C5,1,1)", "#VALUE!", 0U, 37U, false},
      {"=PIVOTBY(1,1,1,C5)", "#VALUE!", 667U, 0U, false},
      {"=PIVOTBY(1,1,1,1,C5)", "#VALUE!", 667U, 0U, false},
      {"=PIVOTBY(1,1,1,1,1,C5)", "#VALUE!", 667U, 0U, false},
      {"=PIVOTBY(1,1,1,1,1,1,C5)", "#VALUE!", 667U, 0U, false},
      {"=PIVOTBY(1,1,1,1,1,1,1,1,C5)", "#VALUE!", 667U, 0U, false},
      {"=PIVOTBY(1,1,1,1,1,1,1,1,1,C5)", "#VALUE!", 667U, 0U, false},
      {"=PIVOTBY(J1:J3,J1:J3,J1:J3,SUM,,,C5)", "#VALUE!", 667U, 0U, false},
      {"=PIVOTBY(J1:J3,J1:J3,J1:J3,SUM,,,,,C5)", "#VALUE!", 667U, 0U, false},
      {"=PIVOTBY(1,1,1,P2,C5)", "#N/A", 0U, 0U, kPlain},
      {"=PIVOTBY(1,1,1,C5,P2)", "#VALUE!", 667U, 0U, false},
      {"=PIVOTBY(1,1,1,P2,1,1,C5)", "#N/A", 0U, 0U, kPlain},
      {"=PIVOTBY(1,1,1,P2,1,1,1,1,C5)", "#N/A", 0U, 0U, kPlain},
      {"=PIVOTBY(1,1,1,C5,1,1,1,1,P2)", "#VALUE!", 667U, 0U, false},
      {"=PIVOTBY(1,1,1,1,1,1,1,1,1,C5,P2)", "#VALUE!", 667U, 0U, false},
      {"=PIVOTBY(1,1,1,1,1,1,1,1,1,P2,C5)", "#N/A", 0U, 0U, kPlain},
      {"=PIVOTBY(1,1,P2,C5)", "#N/A", 0U, 0U, kPlain},
      {"=PIVOTBY(1,1,C5,P2)", "#VALUE!", 667U, 0U, false},
      {"=PIVOTBY(C5,1,1,P2)", "#N/A", 0U, 0U, kPlain},
      {"=PIVOTBY(1,C5,1,P2)", "#N/A", 0U, 0U, kPlain},
      {"=PIVOTBY(1,P2,1,C5)", "#VALUE!", 667U, 0U, false},
  };
  for (const Row& row : rows) {
    SCOPED_TRACE(row.probe);
    Workbook wb = Workbook::create_for_profile(mac_365_ja_jp_profile());
    SetUpGroupbyErrorSheet(&wb);
    Sheet& sheet = wb.sheet(0);
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, row.probe)));
    ASSERT_TRUE(static_cast<bool>(wb.ensure_calculated(default_registry())));
    EXPECT_EQ(Spell(sheet.resolve_cell_value(0U, 0U)), row.shown);
    const std::optional<CellErrorDetail> detail = sheet.error_detail_at(0U, 0U);
    if (row.plain) {
      EXPECT_FALSE(detail.has_value());
    } else if (row.iftab != 0U) {
      ASSERT_TRUE(detail.has_value());
      EXPECT_EQ(detail->shape, CellErrorDetail::Shape::kPropagated);
      EXPECT_EQ(detail->iftab, row.iftab);
    } else if (row.sub_type != 0U) {
      ASSERT_TRUE(detail.has_value());
      EXPECT_EQ(detail->shape, CellErrorDetail::Shape::kSubType);
      EXPECT_EQ(detail->sub_type, row.sub_type);
    }
  }
}

// A sort argument does not lift over a spill: an array holding errors is a sort order whose error entry answers
// #VALUE! sub-type 40 once the function is valid, and the function check's sub-type 37 before that. The kind of the
// held error (rich, plain or #NAME?) does not matter. Measured on Mac Excel 16.118 ja-JP.
TEST(SpillErrorElementArgs, GroupbyAndPivotbySortArgumentsReadAnErrorArrayWhole) {
  struct Row {
    const char* probe;
    std::uint32_t sub_type;
  };
  const Row rows[] = {
      // function argument 1: not a function
      {"=GROUPBY(1,1,1,1,1,Y3#)", 37U},
      {"=PIVOTBY(1,1,1,1,1,1,Y3#)", 37U},
      {"=PIVOTBY(1,1,1,1,1,1,1,1,Y3#)", 37U},
      // function argument SUM
      {"=GROUPBY(J1:J3,J1:J3,SUM,,,Y3#)", 40U},
      {"=GROUPBY(J1:J3,J1:J3,SUM,,,BM1#)", 40U},
      {"=PIVOTBY(J1:J3,J1:J3,J1:J3,SUM,,,Y3#)", 40U},
      {"=PIVOTBY(J1:J3,J1:J3,J1:J3,SUM,,,,,Y3#)", 40U},
  };
  for (const Row& row : rows) {
    SCOPED_TRACE(row.probe);
    Workbook wb = Workbook::create_for_profile(mac_365_ja_jp_profile());
    SetUpGroupbyErrorSheet(&wb);
    Sheet& sheet = wb.sheet(0);
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, row.probe)));
    ASSERT_TRUE(static_cast<bool>(wb.ensure_calculated(default_registry())));
    EXPECT_EQ(Spell(sheet.resolve_cell_value(0U, 0U)), "#VALUE!");
    EXPECT_TRUE(sheet.resolve_cell_value(1U, 0U).is_blank());
    const std::optional<CellErrorDetail> detail = sheet.error_detail_at(0U, 0U);
    ASSERT_TRUE(detail.has_value());
    EXPECT_EQ(detail->shape, CellErrorDetail::Shape::kSubType);
    EXPECT_EQ(detail->sub_type, row.sub_type);
  }
}

// A lone GROUPBY filter beside key fields and values of different row counts: TRUE leaves the row-count sub-type
// 32, FALSE a plain #VALUE!, and an error filter is that error. Measured on Mac Excel 16.118 ja-JP.
TEST(SpillErrorElementArgs, GroupbyLoneFilterBesideMismatchedRows) {
  struct Row {
    const char* probe;
    const char* shown;
    std::uint32_t sub_type;  // 0: saved with no detail
  };
  const Row rows[] = {
      {"=GROUPBY(J1:J3,K1:K2,SUM,,,,TRUE)", "#VALUE!", 32U}, {"=GROUPBY(J1:J3,K1:K2,SUM,,,,FALSE)", "#VALUE!", 0U},
      {"=GROUPBY(J1:J3,K1:K2,SUM,,,,P2)", "#N/A", 0U},       {"=GROUPBY(J1:J3,J1:J3,SUM,,,,P2)", "#N/A", 0U},
      {"=GROUPBY(J1:J3,J1:J3,SUM,,,,NA())", "#N/A", 0U},
  };
  for (const Row& row : rows) {
    SCOPED_TRACE(row.probe);
    Workbook wb = Workbook::create_for_profile(mac_365_ja_jp_profile());
    SetUpGroupbyErrorSheet(&wb);
    Sheet& sheet = wb.sheet(0);
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, row.probe)));
    ASSERT_TRUE(static_cast<bool>(wb.ensure_calculated(default_registry())));
    EXPECT_EQ(Spell(sheet.resolve_cell_value(0U, 0U)), row.shown);
    const std::optional<CellErrorDetail> detail = sheet.error_detail_at(0U, 0U);
    if (row.sub_type == 0U) {
      EXPECT_FALSE(detail.has_value());
    } else {
      ASSERT_TRUE(detail.has_value());
      EXPECT_EQ(detail->shape, CellErrorDetail::Shape::kSubType);
      EXPECT_EQ(detail->sub_type, row.sub_type);
    }
  }
}

std::uint32_t* g_counted_calls = nullptr;

// TEST_COUNTED(x): x, counting each evaluation.
Value CountedImpl(const Value* args, std::uint32_t /*arity*/, Arena& /*arena*/) {
  if (g_counted_calls != nullptr) {
    ++*g_counted_calls;
  }
  return args[0];
}

// The ordered error scan hands each GROUPBY / PIVOTBY argument it reads on to that argument's own read, so a sort
// order or a filter is evaluated once per call.
TEST(LazyLiftArgs, GroupbyAndPivotbySettingAndFilterAreEvaluatedOncePerCall) {
  FunctionRegistry registry;
  register_builtins(registry);
  ASSERT_TRUE(registry.register_function(FunctionDef{"TEST_COUNTED", 1U, 1U, &CountedImpl}));
  const char* const probes[] = {
      "=GROUPBY(J1:J3,J1:J3,SUM,,,TEST_COUNTED(1))",
      "=GROUPBY(J1:J3,J1:J3,SUM,,,,TEST_COUNTED(TRUE))",
      "=PIVOTBY(J1:J3,J1:J3,J1:J3,SUM,,,TEST_COUNTED(1))",
      "=PIVOTBY(J1:J3,J1:J3,J1:J3,SUM,,,,,,TEST_COUNTED(TRUE))",
  };
  for (const char* probe : probes) {
    SCOPED_TRACE(probe);
    Workbook wb = Workbook::create_for_profile(mac_365_ja_jp_profile());
    for (std::uint32_t r = 0; r < 3U; ++r) {
      wb.sheet(0).set_cell_value(r, 9U, Value::number(r + 1.0));
    }
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, probe)));
    std::uint32_t calls = 0U;
    g_counted_calls = &calls;
    ASSERT_TRUE(static_cast<bool>(wb.ensure_calculated(registry)));
    g_counted_calls = nullptr;
    EXPECT_FALSE(wb.sheet(0).resolve_cell_value(0U, 0U).is_error());
    EXPECT_EQ(calls, 1U);
  }
}

// A call dispatch lifts over one argument reads every other argument once, not once per element: the
// volatile range beside the lifted criteria is one draw, so exactly one of the criteria matches it.
TEST(LazyLiftArgs, OtherArgumentsAreEvaluatedOncePerCall) {
  Workbook wb = Workbook::create_for_profile(mac_365_ja_jp_profile());
  Sheet& sheet = wb.sheet(0);
  for (std::uint32_t col = 0; col < 64U; ++col) {
    sheet.set_cell_value(0U, col, Value::number(static_cast<double>(col)));
  }
  ASSERT_TRUE(
      static_cast<bool>(wb.set_cell_formula(0U, 2U, 0U, "=SUM(COUNTIF(OFFSET(A1,0,INT(RAND()*64)),SEQUENCE(64)-1))")));
  for (int draw = 0; draw < 20; ++draw) {
    ASSERT_TRUE(static_cast<bool>(wb.recalc_full(default_registry())));
    const Value total = sheet.resolve_cell_value(2U, 0U);
    ASSERT_TRUE(total.is_number()) << "draw " << draw;
    EXPECT_EQ(total.as_number(), 1.0) << "draw " << draw;
  }
}

// A value argument the call keeps in place is read once too: one draw of the subject text matches exactly one of the
// lifted patterns.
TEST(LazyLiftArgs, KeptValueArgumentIsEvaluatedOncePerCall) {
  Workbook wb = Workbook::create_for_profile(mac_365_ja_jp_profile());
  Sheet& sheet = wb.sheet(0);
  ASSERT_TRUE(static_cast<bool>(
      wb.set_cell_formula(0U, 0U, 0U, "=SUM(--REGEXTEST(TEXT(INT(RAND()*64),\"0\"),\"^\"&(SEQUENCE(64)-1)&\"$\"))")));
  for (int draw = 0; draw < 20; ++draw) {
    ASSERT_TRUE(static_cast<bool>(wb.recalc_full(default_registry())));
    const Value total = sheet.resolve_cell_value(0U, 0U);
    ASSERT_TRUE(total.is_number()) << "draw " << draw;
    EXPECT_EQ(total.as_number(), 1.0) << "draw " << draw;
  }
}

// ---------------------------------------------------------------------------
// A spill reference as a `:` / space-intersection operand
// ---------------------------------------------------------------------------

// D1:D3 = 1, 2, 3; F1 = SEQUENCE(2,2) (F1:G2 = 1, 2, 3, 4); H1 = SEQUENCE(3); the names: `anc` is F1, `sp` is F1#,
// `anc_w` is F1:G2 and `anc_k` is 5; the probe is in A20.
constexpr std::uint32_t kProbeRow = 19U;

Workbook SpillBoxBook(const char* probe) {
  Workbook wb = Workbook::create();
  for (std::uint32_t row = 0; row < 3U; ++row) {
    EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0U, row, 3U, Value::number(static_cast<double>(row + 1U)))));
  }
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 5U, "=SEQUENCE(2,2)")));
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 7U, "=SEQUENCE(3)")));
  EXPECT_TRUE(static_cast<bool>(wb.set_defined_name("anc", "Sheet1!$F$1")));
  EXPECT_TRUE(static_cast<bool>(wb.set_defined_name("sp", "Sheet1!$F$1#")));
  EXPECT_TRUE(static_cast<bool>(wb.set_defined_name("anc_w", "Sheet1!$F$1:$G$2")));
  EXPECT_TRUE(static_cast<bool>(wb.set_defined_name("anc_k", "5")));
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, kProbeRow, 0U, probe))) << probe;
  EXPECT_TRUE(static_cast<bool>(wb.recalc_full(default_registry()))) << probe;
  return wb;
}

Value SpillBoxProbe(const char* probe) {
  const Workbook wb = SpillBoxBook(probe);
  return wb.sheet(0).resolve_cell_value(kProbeRow, 0U);
}

TEST(SpillRangeOperand, BoundingBoxOfASpillAndAnotherEndpoint) {
  struct Row {
    const char* formula;
    double want;
  };
  const Row rows[] = {
      {"=SUM(F1#:D3)", 16.0},
      {"=SUM((F1#):D3)", 16.0},
      {"=SUM(F1#:H1#)", 16.0},
      {"=SUM(F1#:F1#)", 10.0},
      {"=SUM(F1#:INDEX(D1:D3,3))", 16.0},
      {"=SUM(F1#:$D$3)", 16.0},
      {"=SUM(OFFSET(F1,0,0)#:D3)", 16.0},
      {"=SUM(D3:(F1#))", 16.0},
      {"=SUM(anc#:D3)", 16.0},
      {"=SUM(D3:anc#)", 16.0},
      {"=SUM(sp:D3)", 16.0},
      {"=SUM(D3:sp)", 16.0},
      {"=SUM(A1:D3:F1#)", 16.0},
      {"=SUM(F1# D1:G1)", 3.0},
  };
  for (const Row& row : rows) {
    const Value got = SpillBoxProbe(row.formula);
    ASSERT_TRUE(got.is_number()) << row.formula << ": " << got.debug_to_string();
    EXPECT_EQ(got.as_number(), row.want) << row.formula;
  }
}

TEST(SpillRangeOperand, ShapeOfTheBoundingBox) {
  const struct {
    const char* formula;
    double want;
  } rows[] = {{"=ROWS(F1#:D3)", 3.0}, {"=COLUMNS(F1#:D3)", 4.0}, {"=AREAS(F1#:D3)", 1.0}};
  for (const auto& row : rows) {
    const Value got = SpillBoxProbe(row.formula);
    ASSERT_TRUE(got.is_number()) << row.formula << ": " << got.debug_to_string();
    EXPECT_EQ(got.as_number(), row.want) << row.formula;
  }
}

TEST(SpillRangeOperand, BareRangeSpillsTheBoundingBox) {
  const Workbook wb = SpillBoxBook("=F1#:D3");
  const Sheet& sheet = wb.sheet(0);
  const auto number_at = [&sheet](std::uint32_t row, std::uint32_t col) {
    const Value v = sheet.resolve_cell_value(kProbeRow + row, col);
    EXPECT_TRUE(v.is_number()) << row << "," << col << ": " << v.debug_to_string();
    return v.is_number() ? v.as_number() : -1.0;
  };
  // Box D1:G3 spilled from A20: D column, a blank E column, then F1:G2.
  EXPECT_EQ(number_at(0U, 0U), 1.0);
  EXPECT_EQ(number_at(1U, 0U), 2.0);
  EXPECT_EQ(number_at(2U, 0U), 3.0);
  EXPECT_EQ(number_at(0U, 2U), 1.0);
  EXPECT_EQ(number_at(0U, 3U), 2.0);
  EXPECT_EQ(number_at(1U, 2U), 3.0);
  EXPECT_EQ(number_at(1U, 3U), 4.0);
  EXPECT_TRUE(sheet.resolve_cell_value(kProbeRow + 3U, 0U).is_blank());
  EXPECT_TRUE(sheet.resolve_cell_value(kProbeRow, 4U).is_blank());
}

// `#` over a `cell:cell` area applies to the area, which is never a spill anchor, even when it equals a spill range.
TEST(SpillRangeOperand, SpillOverAnAreaIsRef) {
  for (const char* formula :
       {"=SUM(F1#:D3#)", "=SUM(D1:F3#)", "=SUM(D1:F1#)", "=SUM((D1:F3)#)", "=SUM(F1:G2#)", "=SUM(F1#:H1#:D3#)"}) {
    const Value got = SpillBoxProbe(formula);
    ASSERT_TRUE(got.is_error()) << formula << ": " << got.debug_to_string();
    EXPECT_EQ(got.as_error(), ErrorCode::Ref) << formula;
  }
}

// `#` after a trim range applies to the trimmed area, never a spill anchor, even when its right corner anchors one.
TEST(SpillRangeOperand, SpillOverATrimRangeIsRef) {
  for (const char* formula : {"=SUM(D1:.F1#)", "=SUM(D1.:F1#)", "=SUM(D1.:.F1#)", "=SUM((D1:.F1)#)", "=SUM(D1:.F3#)"}) {
    const Value got = SpillBoxProbe(formula);
    ASSERT_TRUE(got.is_error()) << formula << ": " << got.debug_to_string();
    EXPECT_EQ(got.as_error(), ErrorCode::Ref) << formula;
  }
}

// A name as a spill anchor answers the error its reference does: undefined is #NAME?, several cells #REF!, and a
// value that is no reference #VALUE!.
TEST(SpillRangeOperand, NameAnchorErrors) {
  const struct {
    const char* formula;
    ErrorCode want;
  } rows[] = {{"=SUM(anc_w#)", ErrorCode::Ref}, {"=SUM(nosuch#)", ErrorCode::Name}, {"=SUM(anc_k#)", ErrorCode::Value}};
  for (const auto& row : rows) {
    const Value got = SpillBoxProbe(row.formula);
    ASSERT_TRUE(got.is_error()) << row.formula << ": " << got.debug_to_string();
    EXPECT_EQ(got.as_error(), row.want) << row.formula;
  }
}

TEST(SpillRangeOperand, AreaAnchorIsRefThroughAnchorarray) {
  const Value got = SpillBoxProbe("=SUM(ANCHORARRAY(F1:G2))");
  ASSERT_TRUE(got.is_error()) << got.debug_to_string();
  EXPECT_EQ(got.as_error(), ErrorCode::Ref);
}

}  // namespace
}  // namespace eval
}  // namespace formulon
