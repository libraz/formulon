//
// Tests for the dynamic-array (spilling) built-ins. Two layers:
//
//   1. Direct function-pointer tests: invoke the registered SEQUENCE impl
//      against constructed `Value` args. This isolates SEQUENCE's coercion
//      and shape rules from the parser / evaluator.
//   2. End-to-end spill-pipeline tests: parse `=SEQUENCE(...)`, evaluate
//      with `with_mutable_sheet` + `with_formula_cell`, then call
//      `dispatch_array_result` to commit the spill. These exercise the
//      pipeline established by Phases 1-4 (sheet spill table, EvalContext
//      dispatch, spill-aware reads, OOXML anchor / phantom suppression);
//      SEQUENCE is the first acceptance test for that machinery.

#include <array>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <iterator>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "cell.h"
#include "eval/eval_context.h"
#include "eval/eval_profile_scope.h"
#include "eval/eval_state.h"
#include "eval/function_registry.h"
#include "eval/lazy_impls.h"
#include "eval/recalc_engine.h"
#include "eval/tree_walker.h"
#include "gtest/gtest.h"
#include "parser/ast.h"
#include "parser/parser.h"
#include "sheet.h"
#include "sheet_metadata.h"
#include "test_eval_helpers.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

// Looks up SEQUENCE in the process-wide default registry. Asserts on miss
// so a registration regression surfaces as a named test failure instead of
// a null-deref later in each case.
const FunctionDef* SequenceDef() {
  const FunctionDef* def = default_registry().lookup("SEQUENCE");
  EXPECT_NE(def, nullptr) << "SEQUENCE must be registered in the default registry";
  return def;
}

// Invokes SEQUENCE's impl with a fixed-size args array and the given
// arity, returning the produced `Value`. The arena lives on the caller's
// stack so the returned ArrayValue stays readable for assertions.
Value CallSequence(Arena& arena, std::initializer_list<Value> args) {
  const FunctionDef* def = SequenceDef();
  if (def == nullptr) {
    return Value::error(ErrorCode::Name);
  }
  // Copy into a local array so the caller's std::initializer_list backing
  // storage doesn't outlive the call. `Value`'s default ctor is private; we
  // seed the buffer with `Value::blank()` then overwrite the live slots.
  Value buf[4] = {Value::blank(), Value::blank(), Value::blank(), Value::blank()};
  std::size_t i = 0;
  for (const Value& v : args) {
    if (i >= 4U) {
      return Value::error(ErrorCode::Value);
    }
    buf[i++] = v;
  }
  return def->impl(buf, static_cast<std::uint32_t>(args.size()), arena);
}

// ---------------------------------------------------------------------------
// Direct SEQUENCE function-pointer tests
// ---------------------------------------------------------------------------

TEST(BuiltinsDynamicArray, Sequence_OneArg_ReturnsColumnVector) {
  // SEQUENCE(3) is a 3x1 column vector [1, 2, 3] (rows-first convention,
  // confirmed against Mac Excel 365).
  Arena arena;
  const Value v = CallSequence(arena, {Value::number(3.0)});
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_rows(), 3U);
  EXPECT_EQ(v.as_array_cols(), 1U);
  const Value* cells = v.as_array_cells();
  EXPECT_EQ(cells[0], Value::number(1.0));
  EXPECT_EQ(cells[1], Value::number(2.0));
  EXPECT_EQ(cells[2], Value::number(3.0));
}

TEST(BuiltinsDynamicArray, Sequence_TwoArgs_Returns2DGrid) {
  // SEQUENCE(2, 3) is 2x3 row-major: [1,2,3 / 4,5,6].
  Arena arena;
  const Value v = CallSequence(arena, {Value::number(2.0), Value::number(3.0)});
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_rows(), 2U);
  EXPECT_EQ(v.as_array_cols(), 3U);
  const Value* cells = v.as_array_cells();
  for (std::size_t i = 0; i < 6U; ++i) {
    EXPECT_EQ(cells[i], Value::number(static_cast<double>(i + 1U))) << "i=" << i;
  }
}

TEST(BuiltinsDynamicArray, Sequence_FourArgs_RespectsStartAndStep) {
  // SEQUENCE(2, 2, 10, 5) -> [10, 15, 20, 25] in row-major order.
  Arena arena;
  const Value v =
      CallSequence(arena, {Value::number(2.0), Value::number(2.0), Value::number(10.0), Value::number(5.0)});
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_rows(), 2U);
  EXPECT_EQ(v.as_array_cols(), 2U);
  const Value* cells = v.as_array_cells();
  EXPECT_EQ(cells[0], Value::number(10.0));
  EXPECT_EQ(cells[1], Value::number(15.0));
  EXPECT_EQ(cells[2], Value::number(20.0));
  EXPECT_EQ(cells[3], Value::number(25.0));
}

TEST(BuiltinsDynamicArray, Sequence_NegativeStep) {
  // SEQUENCE(3, 1, 10, -2) -> [10, 8, 6]. Step is signed; the formula
  // `start + i*step` works for any sign without special casing.
  Arena arena;
  const Value v =
      CallSequence(arena, {Value::number(3.0), Value::number(1.0), Value::number(10.0), Value::number(-2.0)});
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_rows(), 3U);
  EXPECT_EQ(v.as_array_cols(), 1U);
  const Value* cells = v.as_array_cells();
  EXPECT_EQ(cells[0], Value::number(10.0));
  EXPECT_EQ(cells[1], Value::number(8.0));
  EXPECT_EQ(cells[2], Value::number(6.0));
}

TEST(BuiltinsDynamicArray, Sequence_FractionalStartStep) {
  // SEQUENCE(3, 1, 0.5, 0.25) -> [0.5, 0.75, 1.0]. Exact in IEEE-754
  // because every intermediate is a power-of-two-scaled small integer.
  Arena arena;
  const Value v =
      CallSequence(arena, {Value::number(3.0), Value::number(1.0), Value::number(0.5), Value::number(0.25)});
  ASSERT_TRUE(v.is_array());
  const Value* cells = v.as_array_cells();
  EXPECT_EQ(cells[0].as_number(), 0.5);
  EXPECT_EQ(cells[1].as_number(), 0.75);
  EXPECT_EQ(cells[2].as_number(), 1.0);
}

TEST(BuiltinsDynamicArray, Sequence_NonIntegerRowsTruncates) {
  // SEQUENCE(3.7) truncates rows toward zero -> 3 rows. Mac Excel does
  // the same; tested via direct impl call so the parser's number-literal
  // path is irrelevant.
  Arena arena;
  const Value v = CallSequence(arena, {Value::number(3.7)});
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_rows(), 3U);
  EXPECT_EQ(v.as_array_cols(), 1U);
}

TEST(BuiltinsDynamicArray, Sequence_ZeroRowsReturnsCalc) {
  // SEQUENCE(0) -> #CALC! per Excel 365 (rows must be a positive
  // integer; 0 fails the `> 0` guard).
  Arena arena;
  const Value v = CallSequence(arena, {Value::number(0.0)});
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Calc);
}

TEST(BuiltinsDynamicArray, Sequence_NegativeRowsReturnsValue) {
  // SEQUENCE(-1) -> #VALUE! (truncates to -1, fails `> 0`).
  Arena arena;
  const Value v = CallSequence(arena, {Value::number(-1.0)});
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsDynamicArray, Sequence_TooManyCellsReturnsNum) {
  // 2,000,000 rows * 1 col exceeds the per-call cap (~1M cells). Surface
  // #NUM! to prevent runaway arena allocation -- matches Excel's overflow
  // code for SEQUENCE.
  Arena arena;
  const Value v = CallSequence(arena, {Value::number(2'000'000.0)});
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(BuiltinsDynamicArray, Sequence_ColsExceedingMaxReturnsNum) {
  // cols > Sheet::kMaxCols -> #NUM! before the rows*cols multiplication
  // even runs.
  Arena arena;
  const Value v = CallSequence(arena, {Value::number(1.0), Value::number(50'000.0)});
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(BuiltinsDynamicArray, Sequence_PropagatesErrorArg) {
  // A pre-evaluated error in any arg propagates through the impl's own
  // `coerce_to_number` (the dispatcher would short-circuit it earlier in
  // production; here we hit the impl directly to exercise the in-impl
  // guard).
  Arena arena;
  const Value v = CallSequence(arena, {Value::error(ErrorCode::Div0)});
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(BuiltinsDynamicArray, Sequence_TextArgReturnsValue) {
  // A non-numeric text arg fails coercion -> #VALUE!.
  Arena arena;
  const Value v = CallSequence(arena, {Value::text("abc")});
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsDynamicArray, Sequence_DefaultColsIsOne) {
  // Three-arg form (rows, cols, start) with cols=1 still defaults step to 1.
  Arena arena;
  const Value v = CallSequence(arena, {Value::number(2.0), Value::number(1.0), Value::number(7.0)});
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_rows(), 2U);
  EXPECT_EQ(v.as_array_cols(), 1U);
  const Value* cells = v.as_array_cells();
  EXPECT_EQ(cells[0], Value::number(7.0));
  EXPECT_EQ(cells[1], Value::number(8.0));
}

// ---------------------------------------------------------------------------
// End-to-end spill pipeline tests (parse -> evaluate -> dispatch)
// ---------------------------------------------------------------------------
//
// These tests verify that SEQUENCE flows through the full producer -> spill
// pipeline established by Phases 1-4: the function returns a Value::Array,
// `EvalContext::dispatch_array_result` commits a spill region anchored at
// the formula cell, and downstream reads via `Sheet::resolve_cell_value`
// observe the spilled phantoms. This is the canonical acceptance test for
// the cell-level dynamic-array machinery.

// Convenience: parse `src`, run `evaluate`, then dispatch any array result
// against the supplied context. Returns the post-dispatch scalar value that
// a downstream consumer (the recalc layer, eventually) would propagate.
struct EvalResult {
  Value value;  // Post-dispatch value at the formula cell.
};

EvalResult EvalAndDispatch(std::string_view src, Arena* parse_arena, Arena* eval_arena, const EvalContext& ctx) {
  parser::Parser p(src, *parse_arena);
  parser::AstNode* root = p.parse();
  EXPECT_NE(root, nullptr) << "parse failed for: " << src;
  if (root == nullptr) {
    return {Value::error(ErrorCode::Name)};
  }
  const Value raw = evaluate(*root, *eval_arena, default_registry(), ctx);
  return {ctx.dispatch_array_result(raw)};
}

TEST(SpillPipeline, MacHostSequenceCommitsThreeByOne) {
  // `=SEQUENCE(3)` typed at A1 spills to A1:A3. The dispatcher returns
  // the anchor scalar (1); the spill region carries the full [1, 2, 3]
  // vector and phantom reads through `resolve_cell_value` find the spilled
  // values at A2 / A3.
  Workbook wb = test::mac_workbook();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext base_ctx = test::workbook_context(wb, sheet, state);
  const EvalContext ctx = base_ctx.with_mutable_sheet(sheet).with_formula_cell(0U, 0U);

  Arena parse_arena;
  Arena eval_arena;
  const EvalResult r = EvalAndDispatch("=SEQUENCE(3)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(r.value.is_number());
  EXPECT_EQ(r.value.as_number(), 1.0);

  const SpillRegion* region = sheet.spill_region_at_anchor(0U, 0U);
  ASSERT_NE(region, nullptr);
  EXPECT_EQ(region->rows, 3U);
  EXPECT_EQ(region->cols, 1U);
  ASSERT_EQ(region->cells.size(), 3U);
  EXPECT_EQ(region->cells[0], Value::number(1.0));
  EXPECT_EQ(region->cells[1], Value::number(2.0));
  EXPECT_EQ(region->cells[2], Value::number(3.0));

  // Phantom reads via the spill-aware accessor.
  EXPECT_EQ(sheet.resolve_cell_value(1U, 0U), Value::number(2.0));
  EXPECT_EQ(sheet.resolve_cell_value(2U, 0U), Value::number(3.0));
}

TEST(SpillPipeline, MacHostSequenceCommitsTwoByThreeGrid) {
  // `=SEQUENCE(2, 3)` at A1 spills to a 2x3 rectangle A1:C2 with the
  // row-major fill 1..6. Verifies the dispatcher handles non-degenerate
  // 2D shapes, not just column vectors.
  Workbook wb = test::mac_workbook();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext base_ctx = test::workbook_context(wb, sheet, state);
  const EvalContext ctx = base_ctx.with_mutable_sheet(sheet).with_formula_cell(0U, 0U);

  Arena parse_arena;
  Arena eval_arena;
  const EvalResult r = EvalAndDispatch("=SEQUENCE(2,3)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(r.value.is_number());
  EXPECT_EQ(r.value.as_number(), 1.0);

  const SpillRegion* region = sheet.spill_region_at_anchor(0U, 0U);
  ASSERT_NE(region, nullptr);
  EXPECT_EQ(region->rows, 2U);
  EXPECT_EQ(region->cols, 3U);
  ASSERT_EQ(region->cells.size(), 6U);
  // Phantoms at (0,1), (0,2), (1,0), (1,1), (1,2).
  EXPECT_EQ(sheet.resolve_cell_value(0U, 1U), Value::number(2.0));
  EXPECT_EQ(sheet.resolve_cell_value(0U, 2U), Value::number(3.0));
  EXPECT_EQ(sheet.resolve_cell_value(1U, 0U), Value::number(4.0));
  EXPECT_EQ(sheet.resolve_cell_value(1U, 1U), Value::number(5.0));
  EXPECT_EQ(sheet.resolve_cell_value(1U, 2U), Value::number(6.0));
}

TEST(SpillPipeline, MacHostSequenceCollisionEmitsSpillError) {
  // Pre-populate A2 (in the proposed spill footprint) with a literal.
  // Dispatch must return #SPILL!, leave the literal intact, and register
  // no spill region.
  Workbook wb = test::mac_workbook();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(1U, 0U, Value::number(99.0));
  EvalState state;
  const EvalContext base_ctx = test::workbook_context(wb, sheet, state);
  const EvalContext ctx = base_ctx.with_mutable_sheet(sheet).with_formula_cell(0U, 0U);

  Arena parse_arena;
  Arena eval_arena;
  const EvalResult r = EvalAndDispatch("=SEQUENCE(3)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(r.value.is_error());
  EXPECT_EQ(r.value.as_error(), ErrorCode::Spill);

  // No spill committed; the pre-existing literal at A2 is intact.
  EXPECT_EQ(sheet.spill_region_at_anchor(0U, 0U), nullptr);
  const Cell* literal = sheet.cell_at(1U, 0U);
  ASSERT_NE(literal, nullptr);
  ASSERT_TRUE(literal->cached_value.is_number());
  EXPECT_EQ(literal->cached_value.as_number(), 99.0);
}

TEST(SpillPipeline, MacHostPostSpillCellReadObservesPhantom) {
  // After SEQUENCE(3) spills to A1:A3, evaluating `=A2` from a separate
  // formula cell observes the phantom value at A2 (=2). This exercises
  // Phase 3's spill-aware read switch wired into `EvalContext::resolve_ref`.
  Workbook wb = test::mac_workbook();
  Sheet& sheet = wb.sheet(0);

  // Step 1: commit the spill at A1 by evaluating the producer formula.
  {
    EvalState state;
    const EvalContext base_ctx = test::workbook_context(wb, sheet, state);
    const EvalContext ctx = base_ctx.with_mutable_sheet(sheet).with_formula_cell(0U, 0U);
    Arena parse_arena;
    Arena eval_arena;
    const EvalResult r = EvalAndDispatch("=SEQUENCE(3)", &parse_arena, &eval_arena, ctx);
    ASSERT_TRUE(r.value.is_number());
    ASSERT_NE(sheet.spill_region_at_anchor(0U, 0U), nullptr);
  }

  // Step 2: evaluate `=A2` from C1 (anchor at row 0, col 2). The reference
  // resolver must observe the phantom at A2 = 2, NOT the underlying blank.
  EvalState state;
  const EvalContext base_ctx = test::workbook_context(wb, sheet, state);
  const EvalContext c1_ctx = base_ctx.with_formula_cell(0U, 2U);

  Arena parse_arena;
  Arena eval_arena;
  parser::Parser p("=A2", parse_arena);
  parser::AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  const Value out = evaluate(*root, eval_arena, default_registry(), c1_ctx);
  ASSERT_TRUE(out.is_number());
  EXPECT_EQ(out.as_number(), 2.0);
}

// ---------------------------------------------------------------------------
// TRANSPOSE tests (lazy-dispatched, defined in shape_ops_lazy.cpp)
// ---------------------------------------------------------------------------
//
// TRANSPOSE conceptually belongs to the dynamic-array family but rides the
// lazy-dispatch seam in `tree_walker.cpp` because it must inspect the
// per-argument AST shape (the eager dispatcher would flatten a Range arg
// to a row-major scalar vector and TRANSPOSE would lose the 2D shape).
// The end-to-end pipeline still treats the produced ArrayValue as a
// dynamic-array spill candidate when committed via `dispatch_array_result`.

// Convenience: parse `src`, evaluate, return the resulting Value with no
// dispatch. The returned ArrayValue lives in `eval_arena`.
Value EvalNoDispatch(std::string_view src, Arena* parse_arena, Arena* eval_arena, const EvalContext& ctx) {
  parser::Parser p(src, *parse_arena);
  parser::AstNode* root = p.parse();
  EXPECT_NE(root, nullptr) << "parse failed for: " << src;
  EXPECT_TRUE(p.errors().empty()) << "unexpected errors for: " << src;
  if (root == nullptr) {
    return Value::error(ErrorCode::Name);
  }
  return evaluate(*root, *eval_arena, default_registry(), ctx);
}

TEST(BuiltinsTranspose, Transpose_2x3ArrayLiteral) {
  // `=TRANSPOSE({1,2,3;4,5,6})` -> 3x2 with cells [1,4,2,5,3,6] in
  // row-major order (i.e. column-major over the original literal).
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);

  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalNoDispatch("=TRANSPOSE({1,2,3;4,5,6})", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_rows(), 3U);
  EXPECT_EQ(v.as_array_cols(), 2U);
  const Value* cells = v.as_array_cells();
  EXPECT_EQ(cells[0], Value::number(1.0));
  EXPECT_EQ(cells[1], Value::number(4.0));
  EXPECT_EQ(cells[2], Value::number(2.0));
  EXPECT_EQ(cells[3], Value::number(5.0));
  EXPECT_EQ(cells[4], Value::number(3.0));
  EXPECT_EQ(cells[5], Value::number(6.0));
}

TEST(BuiltinsTranspose, MacHostTransposeRangeArg) {
  // `=TRANSPOSE(A1:B2)` over A1:B2 = {{1, 2}; {3, 4}} -> {{1, 3}; {2, 4}}.
  // This exercises the lazy-dispatch seam: a Range argument retains its
  // 2D shape via `eval_node_as_array` rather than collapsing to a vector.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  sheet.set_cell_value(0U, 0U, Value::number(1.0));
  sheet.set_cell_value(0U, 1U, Value::number(2.0));
  sheet.set_cell_value(1U, 0U, Value::number(3.0));
  sheet.set_cell_value(1U, 1U, Value::number(4.0));
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);

  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalNoDispatch("=TRANSPOSE(A1:B2)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_rows(), 2U);
  EXPECT_EQ(v.as_array_cols(), 2U);
  const Value* cells = v.as_array_cells();
  EXPECT_EQ(cells[0], Value::number(1.0));
  EXPECT_EQ(cells[1], Value::number(3.0));
  EXPECT_EQ(cells[2], Value::number(2.0));
  EXPECT_EQ(cells[3], Value::number(4.0));
}

TEST(BuiltinsTranspose, BlankReferenceCellsBecomeOccupiedArrayCells) {
  // A blank copied out of a worksheet reference stays excluded from COUNTA
  // until an array materialiser lands it in a value array; from there it is
  // an occupied array cell. TRANSPOSE is such a materialiser, so an empty
  // A1:D1 must count 4 through it — and agree with every other route out of
  // the same source range.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);

  Arena parse_arena;
  Arena eval_arena;
  const Value transposed = EvalNoDispatch("=COUNTA(TRANSPOSE(A1:D1))", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(transposed.is_number());
  EXPECT_EQ(transposed.as_number(), 4.0);

  Arena filter_parse_arena;
  Arena filter_eval_arena;
  const Value filtered =
      EvalNoDispatch("=COUNTA(FILTER(A1:D1,{1,1,1,1}))", &filter_parse_arena, &filter_eval_arena, ctx);
  ASSERT_TRUE(filtered.is_number());
  EXPECT_EQ(transposed.as_number(), filtered.as_number());
}

TEST(BuiltinsTranspose, BlankReferenceCellsStayBlankThroughTranspose) {
  // Promotion changes a blank's provenance, not its kind. Only COUNTA reads
  // the provenance bit, so every other consumer must see the transposed
  // cells exactly as it saw the source range's: blank, and not a number.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);

  Arena parse_arena;
  Arena eval_arena;
  const Value counted = EvalNoDispatch("=COUNT(TRANSPOSE(A1:D1))", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(counted.is_number());
  EXPECT_EQ(counted.as_number(), 0.0);

  Arena sum_parse_arena;
  Arena sum_eval_arena;
  const Value summed = EvalNoDispatch("=SUM(TRANSPOSE(A1:D1))", &sum_parse_arena, &sum_eval_arena, ctx);
  ASSERT_TRUE(summed.is_number());
  EXPECT_EQ(summed.as_number(), 0.0);
}

TEST(BuiltinsTranspose, Transpose_Scalar) {
  // `=TRANSPOSE(42)` -> 1x1 array with the scalar wrapped. Mac Excel
  // returns the same scalar; the engine wraps it in a degenerate 1x1
  // ArrayValue so the spill pipeline observes a uniform Array shape.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);

  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalNoDispatch("=TRANSPOSE(42)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_rows(), 1U);
  EXPECT_EQ(v.as_array_cols(), 1U);
  EXPECT_EQ(v.as_array_cells()[0], Value::number(42.0));
}

TEST(BuiltinsTranspose, Transpose_PreservesErrors) {
  // `=TRANSPOSE({1,#N/A;2,3})` -> 2x2 with the error cell pass-through.
  // TRANSPOSE does not propagate errors at the function level — it just
  // moves cells; `#N/A` lands at its transposed position intact.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);

  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalNoDispatch("=TRANSPOSE({1,#N/A;2,3})", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_rows(), 2U);
  EXPECT_EQ(v.as_array_cols(), 2U);
  const Value* cells = v.as_array_cells();
  // Expected layout (row-major): [1, 2, #N/A, 3].
  EXPECT_EQ(cells[0], Value::number(1.0));
  EXPECT_EQ(cells[1], Value::number(2.0));
  ASSERT_TRUE(cells[2].is_error());
  EXPECT_EQ(cells[2].as_error(), ErrorCode::NA);
  EXPECT_EQ(cells[3], Value::number(3.0));
}

TEST(BuiltinsTranspose, Transpose_Twice) {
  // TRANSPOSE is its own inverse: `=TRANSPOSE(TRANSPOSE({1,2,3;4,5,6}))`
  // returns the original 2x3 array.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);

  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalNoDispatch("=TRANSPOSE(TRANSPOSE({1,2,3;4,5,6}))", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_rows(), 2U);
  EXPECT_EQ(v.as_array_cols(), 3U);
  const Value* cells = v.as_array_cells();
  for (std::size_t i = 0; i < 6U; ++i) {
    EXPECT_EQ(cells[i], Value::number(static_cast<double>(i + 1U))) << "i=" << i;
  }
}

TEST(BuiltinsTranspose, Transpose_PropagatesArgError) {
  // `=TRANSPOSE(1/0)`: the argument evaluates to `#DIV/0!`. TRANSPOSE
  // surfaces the scalar error verbatim (no array wrapper) so callers see
  // the canonical short-circuit shape.
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);

  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalNoDispatch("=TRANSPOSE(1/0)", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(BuiltinsTranspose, Transpose_TextValuesPassThrough) {
  // `=TRANSPOSE({"a","b";"c","d"})` -> 2x2 with cells {"a","c","b","d"}.
  // Text payloads survive the transposition unchanged (the cells are
  // shallow-copied; the string_view storage is the literal's arena which
  // outlives the eval arena for the duration of the assertion).
  Workbook wb = Workbook::create();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx = test::mac_context(wb, sheet, state);

  Arena parse_arena;
  Arena eval_arena;
  const Value v = EvalNoDispatch("=TRANSPOSE({\"a\",\"b\";\"c\",\"d\"})", &parse_arena, &eval_arena, ctx);
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_rows(), 2U);
  EXPECT_EQ(v.as_array_cols(), 2U);
  const Value* cells = v.as_array_cells();
  ASSERT_TRUE(cells[0].is_text());
  EXPECT_EQ(cells[0].as_text(), std::string_view("a"));
  ASSERT_TRUE(cells[1].is_text());
  EXPECT_EQ(cells[1].as_text(), std::string_view("c"));
  ASSERT_TRUE(cells[2].is_text());
  EXPECT_EQ(cells[2].as_text(), std::string_view("b"));
  ASSERT_TRUE(cells[3].is_text());
  EXPECT_EQ(cells[3].as_text(), std::string_view("d"));
}

// ---------------------------------------------------------------------------
// RANDARRAY -- direct function-pointer tests
// ---------------------------------------------------------------------------

const FunctionDef* RandArrayDef() {
  const FunctionDef* def = default_registry().lookup("RANDARRAY");
  EXPECT_NE(def, nullptr) << "RANDARRAY must be registered in the default registry";
  return def;
}

Value CallRandArray(Arena& arena, std::initializer_list<Value> args) {
  const FunctionDef* def = RandArrayDef();
  if (def == nullptr) {
    return Value::error(ErrorCode::Name);
  }
  Value buf[5] = {Value::blank(), Value::blank(), Value::blank(), Value::blank(), Value::blank()};
  std::size_t i = 0;
  for (const Value& v : args) {
    if (i >= 5U) {
      break;
    }
    buf[i++] = v;
  }
  return def->impl(buf, static_cast<std::uint32_t>(args.size()), arena);
}

TEST(BuiltinsRandarray, ZeroArgsReturnsScalarRange01) {
  // RANDARRAY() -> 1x1 array with a single uniform real in [0, 1).
  Arena arena;
  const Value v = CallRandArray(arena, {});
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 1U);
  ASSERT_EQ(v.as_array_cols(), 1U);
  const Value& cell = v.as_array_cells()[0];
  ASSERT_TRUE(cell.is_number());
  EXPECT_GE(cell.as_number(), 0.0);
  EXPECT_LT(cell.as_number(), 1.0);
}

TEST(BuiltinsRandarray, ShapeRowsByCols) {
  // RANDARRAY(3, 4) -> 3x4 numeric grid in [0, 1).
  Arena arena;
  const Value v = CallRandArray(arena, {Value::number(3), Value::number(4)});
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 3U);
  ASSERT_EQ(v.as_array_cols(), 4U);
  const Value* cells = v.as_array_cells();
  for (std::size_t i = 0; i < 12U; ++i) {
    ASSERT_TRUE(cells[i].is_number());
    EXPECT_GE(cells[i].as_number(), 0.0);
    EXPECT_LT(cells[i].as_number(), 1.0);
  }
}

TEST(BuiltinsRandarray, RealRangeRespected) {
  // 100 cells in [10, 20) -- bound check + statistical "not all equal"
  // guard so a regression that fills the array with `min` is caught.
  Arena arena;
  const Value v = CallRandArray(arena, {Value::number(10), Value::number(10), Value::number(10), Value::number(20)});
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 10U);
  ASSERT_EQ(v.as_array_cols(), 10U);
  const Value* cells = v.as_array_cells();
  bool any_distinct = false;
  for (std::size_t i = 0; i < 100U; ++i) {
    ASSERT_TRUE(cells[i].is_number());
    EXPECT_GE(cells[i].as_number(), 10.0);
    EXPECT_LT(cells[i].as_number(), 20.0);
    if (i > 0 && cells[i].as_number() != cells[0].as_number()) {
      any_distinct = true;
    }
  }
  EXPECT_TRUE(any_distinct) << "RANDARRAY produced 100 identical samples; check RNG wiring";
}

TEST(BuiltinsRandarray, WholeNumberIntegerInclusiveRange) {
  // whole_number = TRUE samples integers in [1, 6] (a six-sided die).
  Arena arena;
  const Value v = CallRandArray(
      arena, {Value::number(50), Value::number(1), Value::number(1), Value::number(6), Value::boolean(true)});
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 50U);
  ASSERT_EQ(v.as_array_cols(), 1U);
  const Value* cells = v.as_array_cells();
  for (std::size_t i = 0; i < 50U; ++i) {
    ASSERT_TRUE(cells[i].is_number());
    const double n = cells[i].as_number();
    EXPECT_GE(n, 1.0);
    EXPECT_LE(n, 6.0);
    EXPECT_EQ(std::trunc(n), n) << "whole_number=TRUE must produce integer values";
  }
}

TEST(BuiltinsRandarray, MinEqualsMaxIsDeterministic) {
  // When min == max (and whole_number=FALSE) every cell must equal the
  // shared bound -- guards against `uniform_real_distribution`'s
  // implementation-defined behaviour at degenerate ranges.
  Arena arena;
  const Value v = CallRandArray(arena, {Value::number(2), Value::number(2), Value::number(7.5), Value::number(7.5)});
  ASSERT_TRUE(v.is_array());
  const Value* cells = v.as_array_cells();
  for (std::size_t i = 0; i < 4U; ++i) {
    ASSERT_TRUE(cells[i].is_number());
    EXPECT_EQ(cells[i].as_number(), 7.5);
  }
}

TEST(BuiltinsRandarray, HugeIntegralSingletonsArePreserved) {
  // Bounds outside int64_t still represent exact integral doubles. A
  // singleton must be returned unchanged instead of being cast through the
  // signed integer distribution's implementation-defined domain.
  for (const auto& sample : {std::pair<double, double>(1e20, 1e20), std::pair<double, double>(-1e20, -1e20)}) {
    Arena arena;
    const Value v = CallRandArray(arena, {Value::number(1), Value::number(1), Value::number(sample.first),
                                          Value::number(sample.second), Value::boolean(true)});
    ASSERT_TRUE(v.is_array());
    ASSERT_TRUE(v.as_array_cells()[0].is_number());
    EXPECT_EQ(v.as_array_cells()[0].as_number(), sample.first);
  }
}

TEST(BuiltinsRandarray, Int64BoundaryInputsStayFiniteAndIntegral) {
  // -2^63 is representable in int64_t; the nearest representable double below
  // +2^63 is also safe. The exact +2^63 endpoint and a value below -2^63 are
  // intentionally unsafe integer-distribution inputs and must still remain
  // valid double-valued results.
  const double safe_lower = -9223372036854775808.0;
  const double safe_upper = 9223372036854774784.0;
  const double unsafe_lower = -9223372036854777856.0;
  const double unsafe_upper = 9223372036854777856.0;
  const std::array<std::pair<double, double>, 4> bounds = {{
      {safe_lower, safe_lower},
      {safe_upper, safe_upper},
      {unsafe_lower, unsafe_lower},
      {unsafe_upper, unsafe_upper},
  }};
  for (const auto& sample : bounds) {
    Arena arena;
    const Value v = CallRandArray(arena, {Value::number(1), Value::number(1), Value::number(sample.first),
                                          Value::number(sample.second), Value::boolean(true)});
    ASSERT_TRUE(v.is_array());
    ASSERT_TRUE(v.as_array_cells()[0].is_number());
    const double x = v.as_array_cells()[0].as_number();
    EXPECT_TRUE(std::isfinite(x));
    EXPECT_EQ(x, sample.first);
    EXPECT_EQ(std::trunc(x), x);
  }
}

TEST(BuiltinsRandarray, HugeIntegralRangesStayInRange) {
  const std::array<std::pair<double, double>, 3> ranges = {{
      {1e20, 1e21},
      {-1e21, -1e20},
      {-1e20, 1e20},
  }};
  for (const auto& sample : ranges) {
    Arena arena;
    const Value v = CallRandArray(arena, {Value::number(200), Value::number(1), Value::number(sample.first),
                                          Value::number(sample.second), Value::boolean(true)});
    ASSERT_TRUE(v.is_array());
    const Value* cells = v.as_array_cells();
    for (std::size_t i = 0; i < 200U; ++i) {
      ASSERT_TRUE(cells[i].is_number()) << "iter=" << i;
      const double x = cells[i].as_number();
      EXPECT_TRUE(std::isfinite(x)) << "iter=" << i;
      EXPECT_GE(x, sample.first) << "iter=" << i;
      EXPECT_LE(x, sample.second) << "iter=" << i;
      EXPECT_EQ(std::trunc(x), x) << "iter=" << i;
    }
  }
}

TEST(BuiltinsRandarray, HugeRealRangeStaysFiniteAndHalfOpen) {
  constexpr double kMin = -1e308;
  constexpr double kMax = 1e308;
  Arena arena;
  const Value v =
      CallRandArray(arena, {Value::number(200), Value::number(1), Value::number(kMin), Value::number(kMax)});
  ASSERT_TRUE(v.is_array());
  const Value* cells = v.as_array_cells();
  for (std::size_t i = 0; i < 200U; ++i) {
    ASSERT_TRUE(cells[i].is_number()) << "iter=" << i;
    const double x = cells[i].as_number();
    EXPECT_TRUE(std::isfinite(x)) << "iter=" << i;
    EXPECT_GE(x, kMin) << "iter=" << i;
    EXPECT_LT(x, kMax) << "iter=" << i;
  }
}

TEST(BuiltinsRandarray, MinGreaterThanMaxReturnsValue) {
  Arena arena;
  const Value v = CallRandArray(arena, {Value::number(1), Value::number(1), Value::number(5), Value::number(2)});
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsRandarray, WholeNumberWithFractionalBoundReturnsValue) {
  // whole_number = TRUE with min = 1.5 must surface #VALUE!.
  Arena arena;
  const Value v = CallRandArray(
      arena, {Value::number(1), Value::number(1), Value::number(1.5), Value::number(10), Value::boolean(true)});
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsRandarray, ZeroRowsReturnsCalc) {
  Arena arena;
  const Value v = CallRandArray(arena, {Value::number(0), Value::number(3)});
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Calc);
}

TEST(BuiltinsRandarray, NegativeColsReturnsValue) {
  Arena arena;
  const Value v = CallRandArray(arena, {Value::number(2), Value::number(-1)});
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsRandarray, OversizeReturnsNum) {
  // Hit the kMaxSequenceCells (1<<20) ceiling shared with SEQUENCE.
  Arena arena;
  const Value v = CallRandArray(arena, {Value::number(2000), Value::number(2000)});
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

// ---------------------------------------------------------------------------
// MUNIT -- direct function-pointer tests
// ---------------------------------------------------------------------------

const FunctionDef* MUnitDef() {
  const FunctionDef* def = default_registry().lookup("MUNIT");
  EXPECT_NE(def, nullptr) << "MUNIT must be registered in the default registry";
  return def;
}

Value CallMUnit(Arena& arena, Value n) {
  const FunctionDef* def = MUnitDef();
  if (def == nullptr) {
    return Value::error(ErrorCode::Name);
  }
  Value buf[1] = {n};
  return def->impl(buf, 1U, arena);
}

Value EvalMUnitFormula(std::string_view src) {
  Arena parse_arena;
  Arena eval_arena;
  parser::Parser p(src, parse_arena);
  parser::AstNode* root = p.parse();
  EXPECT_NE(root, nullptr) << "parse failed for: " << src;
  EXPECT_TRUE(p.errors().empty()) << "unexpected errors for: " << src;
  if (root == nullptr) {
    return Value::error(ErrorCode::Name);
  }
  Workbook wb = test::mac_workbook();
  Sheet& sheet = wb.sheet(0);
  EvalState state;
  const EvalContext ctx = test::workbook_context(wb, sheet, state);
  return evaluate(*root, eval_arena, default_registry(), ctx);
}

TEST(BuiltinsMunit, ThreeReturns3x3Identity) {
  Arena arena;
  const Value v = CallMUnit(arena, Value::number(3));
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_rows(), 3U);
  EXPECT_EQ(v.as_array_cols(), 3U);
  const Value* cells = v.as_array_cells();
  for (std::uint32_t r = 0; r < 3U; ++r) {
    for (std::uint32_t c = 0; c < 3U; ++c) {
      const double expected = (r == c) ? 1.0 : 0.0;
      EXPECT_EQ(cells[r * 3U + c].as_number(), expected);
    }
  }
}

TEST(BuiltinsMunit, OneReturns1x1) {
  Arena arena;
  const Value v = CallMUnit(arena, Value::number(1));
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_rows(), 1U);
  EXPECT_EQ(v.as_array_cols(), 1U);
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 1.0);
}

TEST(BuiltinsMunit, FractionalArgTruncates) {
  // 3.7 -> 3.
  Arena arena;
  const Value v = CallMUnit(arena, Value::number(3.7));
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_rows(), 3U);
}

TEST(BuiltinsMunit, IndexCanNavigateNestedMunit) {
  const Value diagonal = EvalMUnitFormula("=INDEX(MUNIT(3), 2, 2)");
  ASSERT_TRUE(diagonal.is_number()) << diagonal.debug_to_string();
  EXPECT_EQ(diagonal.as_number(), 1.0);

  const Value off_diagonal = EvalMUnitFormula("=INDEX(MUNIT(3), 1, 3)");
  ASSERT_TRUE(off_diagonal.is_number()) << off_diagonal.debug_to_string();
  EXPECT_EQ(off_diagonal.as_number(), 0.0);
}

TEST(BuiltinsMunit, SumproductCanNavigateNestedMunit) {
  const Value v = EvalMUnitFormula("=SUMPRODUCT(MUNIT(4))");
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 4.0);
}

TEST(BuiltinsMunit, ZeroArgReturnsValue) {
  Arena arena;
  const Value v = CallMUnit(arena, Value::number(0));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsMunit, NegativeArgReturnsValue) {
  Arena arena;
  const Value v = CallMUnit(arena, Value::number(-1));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsMunit, OversizeReturnsNum) {
  // n=2000 -> 4M cells, exceeds the 1M kMaxSequenceCells ceiling.
  Arena arena;
  const Value v = CallMUnit(arena, Value::number(2000));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Num);
}

TEST(BuiltinsMunit, TextArgPropagatesValue) {
  Arena arena;
  const Value v = CallMUnit(arena, Value::text("hello"));
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

// The cells of `src`'s result, row-major: a number as itself, an error as its code, any other kind as "kind".
std::vector<std::string> ResultCells(std::string_view src) {
  Arena parse_arena;
  Arena eval_arena;
  parser::Parser p(src, parse_arena);
  parser::AstNode* root = p.parse();
  EXPECT_NE(root, nullptr) << "parse failed for: " << src;
  if (root == nullptr) {
    return {};
  }
  Workbook wb = test::mac_workbook();
  EvalState state;
  const EvalContext ctx = test::workbook_context(wb, wb.sheet(0), state);
  const Value v = evaluate(*root, eval_arena, default_registry(), ctx);
  const auto describe = [](const Value& cell) -> std::string {
    if (cell.is_number()) {
      return std::to_string(cell.as_number());
    }
    if (cell.is_error()) {
      return "error " + std::to_string(static_cast<int>(cell.as_error()));
    }
    return cell.is_array() ? "array" : "other";
  };
  if (!v.is_array()) {
    return {describe(v)};
  }
  std::vector<std::string> out;
  const std::size_t n = static_cast<std::size_t>(v.as_array_rows()) * v.as_array_cols();
  for (std::size_t i = 0; i < n; ++i) {
    out.push_back(describe(v.as_array()->cells[i]));
  }
  return out;
}

// SEQUENCE, MUNIT and RANDARRAY lifted over an array argument: each position holds the top-left element of the
// array its call answers.
TEST(BuiltinsDynamicArray, LiftedGeneratorTakesEachCallsTopLeftElement) {
  const std::string one = std::to_string(1.0);
  const std::string seven = std::to_string(7.0);
  const std::string nine = std::to_string(9.0);
  EXPECT_EQ(ResultCells("=SEQUENCE({1;2})"), (std::vector<std::string>{one, one}));
  EXPECT_EQ(ResultCells("=SEQUENCE({3;4},1,7)"), (std::vector<std::string>{seven, seven}));
  EXPECT_EQ(ResultCells("=SEQUENCE(2,{1,3})"), (std::vector<std::string>{one, one}));
  EXPECT_EQ(ResultCells("=MUNIT({2;3})"), (std::vector<std::string>{one, one}));
  EXPECT_EQ(ResultCells("=RANDARRAY({2;3},1,9,9)"), (std::vector<std::string>{nine, nine}));
  EXPECT_EQ(ResultCells("=SUM(SEQUENCE({1;2}))"), (std::vector<std::string>{std::to_string(2.0)}));
}

// An aggregator that answers an array still gives its group's #VALUE!: the top-left rule is the scalar lift's only.
TEST(BuiltinsDynamicArray, AggregatorArrayResultKeepsItsGroupError) {
  const std::string value_error = "error " + std::to_string(static_cast<int>(ErrorCode::Value));
  EXPECT_EQ(ResultCells("=GROUPBY({1;2},{1;2},LAMBDA(v,SEQUENCE(2)),0,0)"),
            (std::vector<std::string>{std::to_string(1.0), value_error, std::to_string(2.0), value_error}));
}

// The group value each cell of `src`'s raw result carries, row-major: "-" for none, "whole" for an array the
// function returned as it is, "computed" for one it computed element by element. `names` are workbook names.
std::vector<std::string> GroupValueMarks(std::string_view src,
                                         const std::vector<std::pair<std::string, std::string>>& names = {}) {
  Arena parse_arena;
  Arena eval_arena;
  parser::Parser p(src, parse_arena);
  parser::AstNode* root = p.parse();
  EXPECT_NE(root, nullptr) << "parse failed for: " << src;
  if (root == nullptr) {
    return {};
  }
  Workbook wb = test::mac_workbook();
  for (const auto& [name, formula] : names) {
    EXPECT_TRUE(static_cast<bool>(wb.set_defined_name(name, formula))) << name;
  }
  EvalState state;
  const EvalContext ctx = test::workbook_context(wb, wb.sheet(0), state);
  const ScopedEvalProfile profile(ctx.excel_profile());
  const Value v = eval_node(*root, eval_arena, default_registry(), ctx);
  if (!v.is_array()) {
    return {"not an array"};
  }
  std::vector<std::string> out;
  const std::size_t n = static_cast<std::size_t>(v.as_array_rows()) * v.as_array_cols();
  for (std::size_t i = 0; i < n; ++i) {
    const Value& cell = v.as_array()->cells[i];
    if (cell.error_group_value() == nullptr) {
      out.emplace_back("-");
    } else {
      out.emplace_back(cell.error_group_value_computed() ? "computed" : "whole");
    }
  }
  return out;
}

// A group's array result is computed when the function's own evaluation lifted a scalar call or an operator over
// an array; INDEX picking one value gives back the lifts its array argument made; a name's body is its own context.
TEST(BuiltinsDynamicArray, GroupValueRecordsWhetherItWasComputed) {
  using Marks = std::vector<std::string>;
  const auto marks = [](const char* fn) {
    return GroupValueMarks(std::string("=GROUPBY({\"A\";\"B\"},{1;2},") + fn + ",0,0)");
  };
  EXPECT_EQ(marks("LAMBDA(v,SEQUENCE(2))"), (Marks{"-", "whole", "-", "whole"}));
  EXPECT_EQ(marks("LAMBDA(v,SEQUENCE(2)+0)"), (Marks{"-", "computed", "-", "computed"}));
  EXPECT_EQ(marks("LAMBDA(v,-SEQUENCE(2))"), (Marks{"-", "computed", "-", "computed"}));
  EXPECT_EQ(marks("LAMBDA(v,ROW(A1:A2))"), (Marks{"-", "computed", "-", "computed"}));
  EXPECT_EQ(marks("LAMBDA(v,SEQUENCE(INDEX(SEQUENCE(2)+0,2,1)))"), (Marks{"-", "whole", "-", "whole"}));
  EXPECT_EQ(marks("LAMBDA(v,SEQUENCE(INDEX({1;2;3},SUM(SEQUENCE(2)+0))))"), (Marks{"-", "computed", "-", "computed"}));
  EXPECT_EQ(marks("LAMBDA(v,INDEX(SEQUENCE(2)+0,0,1))"), (Marks{"-", "computed", "-", "computed"}));
  EXPECT_EQ(marks("SUM"), (Marks{"-", "-", "-", "-"}));
}

TEST(BuiltinsDynamicArray, GroupValueOfANamedBodyIsNotComputed) {
  using Marks = std::vector<std::string>;
  const std::vector<std::pair<std::string, std::string>> names = {
      {"LIFTED", "=SEQUENCE(2)+0"},
      {"LIFTFN", "=LAMBDA(v,SEQUENCE(2)+0)"},
  };
  EXPECT_EQ(GroupValueMarks("=GROUPBY({\"A\";\"B\"},{1;2},LAMBDA(v,LIFTED),0,0)", names),
            (Marks{"-", "whole", "-", "whole"}));
  EXPECT_EQ(GroupValueMarks("=GROUPBY({\"A\";\"B\"},{1;2},LIFTFN,0,0)", names), (Marks{"-", "whole", "-", "whole"}));
  EXPECT_EQ(GroupValueMarks("=GROUPBY({\"A\";\"B\"},{1;2},LAMBDA(v,LIFTFN(v)),0,0)", names),
            (Marks{"-", "whole", "-", "whole"}));
  EXPECT_EQ(GroupValueMarks("=GROUPBY({\"A\";\"B\"},{1;2},LAMBDA(v,LIFTFN(v)+0),0,0)", names),
            (Marks{"-", "computed", "-", "computed"}));
}

// No group's array leaves the evaluation: a spill member, a defined name's result and an ad-hoc evaluation all
// hold a plain #VALUE!; INDEX picking a group cell gives the values of its array.
TEST(BuiltinsDynamicArray, GroupValueNeverLeavesTheEvaluation) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(
      static_cast<bool>(wb.set_defined_name("GRP", "=GROUPBY({\"A\";\"B\"},{1;2},LAMBDA(v,SEQUENCE(2)+0),0,0)")));
  ASSERT_TRUE(
      static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=GROUPBY({\"A\";\"B\"},{1;2},LAMBDA(v,SEQUENCE(2)+0),0,0)")));
  ASSERT_TRUE(static_cast<bool>(
      wb.set_cell_formula(0U, 0U, 3U, "=INDEX(GROUPBY({\"A\";\"B\"},{1;2},LAMBDA(v,SEQUENCE(2)),0,0),1,2)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 4U, "=INDEX(GRP,1,2)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 5U, "=GRP")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  const std::pair<std::uint32_t, std::uint32_t> cells[] = {{0U, 1U}, {1U, 1U}, {0U, 6U}, {1U, 6U}};
  for (const auto& [row, col] : cells) {
    SCOPED_TRACE(std::to_string(row) + "," + std::to_string(col));
    const Value v = wb.sheet(0U).resolve_cell_value(row, col);
    ASSERT_TRUE(v.is_error());
    EXPECT_EQ(v.as_error(), ErrorCode::Value);
    EXPECT_EQ(v.error_group_value(), nullptr);
  }
  EXPECT_EQ(wb.sheet(0U).resolve_cell_value(0U, 3U), Value::number(1.0));
  EXPECT_EQ(wb.sheet(0U).resolve_cell_value(1U, 3U), Value::blank());
  EXPECT_EQ(wb.sheet(0U).resolve_cell_value(0U, 4U), Value::number(1.0));
  EXPECT_EQ(wb.sheet(0U).resolve_cell_value(1U, 4U), Value::number(2.0));

  Arena parse_arena;
  Arena eval_arena;
  parser::Parser p("=GRP", parse_arena);
  parser::AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  EvalState state;
  const EvalContext ctx = test::workbook_context(wb, wb.sheet(0), state);
  const Value v = evaluate(*root, eval_arena, default_registry(), ctx);
  ASSERT_TRUE(v.is_array());
  const std::size_t n = static_cast<std::size_t>(v.as_array_rows()) * v.as_array_cols();
  for (std::size_t i = 0; i < n; ++i) {
    EXPECT_EQ(v.as_array()->cells[i].error_group_value(), nullptr);
  }
}

// INDEX picking a group cell gives the group's array. One the function computed element by element reads whole;
// any other is selected: a reader of one value (an operator, an eager argument, TYPE, the formula's result) takes
// its top-left cell, while a LAMBDA parameter, ROWS / COLUMNS and the passers between them keep it whole.
// XLOOKUP's result and a MAP element read a group cell whole.
TEST(BuiltinsDynamicArray, GroupElementReadsWholeOrTopLeftByReader) {
  using Cells = std::vector<std::string>;
  const auto group = [](const char* fn) {
    return std::string("GROUPBY({\"A\";\"B\"},{1;2},LAMBDA(v,") + fn + "),0,0)";
  };
  const std::string plain = group("SEQUENCE(1,3)");
  const std::string lifted = group("SEQUENCE(1,3)+0");
  const std::string column = group("SEQUENCE(3)");
  const auto cells = [](const std::string& formula) { return ResultCells("=" + formula); };
  const auto num = [](double d) { return std::to_string(d); };
  const std::string calc_error = "error " + std::to_string(static_cast<int>(ErrorCode::Calc));
  const Cells whole{num(1), num(2), num(3)};

  EXPECT_EQ(cells("INDEX(" + plain + ",1,2)"), (Cells{num(1)}));
  EXPECT_EQ(cells("INDEX(" + lifted + ",1,2)"), whole);
  EXPECT_EQ(cells("INDEX(" + plain + ",1,2)+0"), (Cells{num(1)}));
  EXPECT_EQ(cells("-INDEX(" + plain + ",1,2)"), (Cells{num(-1)}));
  EXPECT_EQ(cells("INDEX(" + lifted + ",1,2)+0"), whole);
  EXPECT_EQ(cells("@INDEX(" + lifted + ",1,2)"), (Cells{num(1)}));
  EXPECT_EQ(cells("TYPE(INDEX(" + plain + ",1,2))"), (Cells{num(1)}));
  EXPECT_EQ(cells("TYPE(INDEX(" + lifted + ",1,2))"), (Cells{num(64)}));
  EXPECT_EQ(cells("--ISERROR(INDEX(" + plain + ",1,2))"), (Cells{num(0)}));
  EXPECT_EQ(cells("LET(x,INDEX(" + plain + ",1,2),x)"), (Cells{num(1)}));
  EXPECT_EQ(cells("IFERROR(INDEX(" + plain + ",1,2),0)"), (Cells{num(1)}));
  EXPECT_EQ(cells("IF(TRUE,INDEX(" + plain + ",1,2))"), (Cells{num(1)}));
  EXPECT_EQ(cells("LAMBDA(e,e)(INDEX(" + plain + ",1,2))"), whole);
  EXPECT_EQ(cells("COLUMNS(INDEX(" + plain + ",1,2))"), (Cells{num(3)}));
  EXPECT_EQ(cells("ROWS(INDEX(" + column + ",1,2))"), (Cells{num(3)}));
  EXPECT_EQ(cells("INDEX(" + plain + ",{1;2},2)"), (Cells{num(1), num(1)}));

  const std::string lookup = "XLOOKUP(\"A\",TAKE(" + plain + ",,1),TAKE(" + plain + ",,-1))";
  EXPECT_EQ(cells(lookup), whole);
  EXPECT_EQ(cells("TYPE(" + lookup + ")"), (Cells{num(64)}));
  EXPECT_EQ(cells("@" + lookup), (Cells{num(1)}));

  const std::string elements = "TAKE(" + plain + ",,-1)";
  EXPECT_EQ(cells("MAP(" + elements + ",LAMBDA(e,TYPE(e)))"), (Cells{num(64), num(64)}));
  EXPECT_EQ(cells("MAP(" + elements + ",LAMBDA(e,COLUMNS(e)))"), (Cells{num(3), num(3)}));
  EXPECT_EQ(cells("MAP(" + elements + ",LAMBDA(e,SUM(e)))"), (Cells{num(6), num(6)}));
  EXPECT_EQ(cells("MAP(" + elements + ",LAMBDA(e,e))"), (Cells{calc_error}));
}

// A group's function computes its array element by element when a one-value read lifts: an operator or a one-value
// argument over a lambda helper's callback parameter, an operator ROWS sizes, IFERROR and the lookups over an array,
// and an operator over a one-cell array.
TEST(BuiltinsDynamicArray, GroupElementComputedByLiftingRead) {
  using Cells = std::vector<std::string>;
  const auto picked = [](const char* fn) {
    return ResultCells(std::string("=INDEX(GROUPBY({\"A\";\"B\"},{1;2},LAMBDA(v,") + fn + "),0,0),1,2)");
  };
  const auto num = [](double d) { return std::to_string(d); };
  const Cells whole{num(1), num(2), num(3)};
  const Cells top_left{num(1)};

  EXPECT_EQ(picked("MAP(SEQUENCE(3),LAMBDA(x,x+0))"), whole);
  EXPECT_EQ(picked("MAP(SEQUENCE(3),LAMBDA(x,LET(a,x+0,a)))"), whole);
  EXPECT_EQ(picked("MAKEARRAY(3,1,LAMBDA(r,c,r*1))"), whole);
  EXPECT_EQ(picked("MAP(SEQUENCE(3),LAMBDA(x,ABS(x)))"), whole);
  EXPECT_EQ(picked("MAP(SEQUENCE(3),LAMBDA(x,MATCH(x,{1;2;3},0)))"), whole);
  EXPECT_EQ(picked("MAP(SEQUENCE(3),LAMBDA(x,INDEX({1;2;3},x)))"), whole);
  EXPECT_EQ(picked("SEQUENCE(ROWS(SEQUENCE(3)+0))"), whole);
  EXPECT_EQ(picked("IFERROR(SEQUENCE(3),0)"), whole);
  EXPECT_EQ(picked("XMATCH(SEQUENCE(3),{1;2;3})"), whole);
  EXPECT_EQ(picked("VSTACK(SEQUENCE(2),SEQUENCE(1)+2)"), whole);

  EXPECT_EQ(picked("MAP(SEQUENCE(3),LAMBDA(x,x))"), top_left);
  EXPECT_EQ(picked("MAP(SEQUENCE(3),LAMBDA(x,SUM(x)))"), top_left);
  EXPECT_EQ(picked("MAP(SEQUENCE(3),LAMBDA(x,TAKE(x,1)))"), top_left);
  EXPECT_EQ(picked("MAP(SEQUENCE(3),LAMBDA(x,LET(a,x,a)))"), top_left);
  EXPECT_EQ(picked("VSTACK(SEQUENCE(3),1+0)"), top_left);
}

// A reducer reads a group cell holding an array by its own rule: SUM, COUNT and COUNTA walk the array; AVERAGE,
// MAX, MIN, MEDIAN, PRODUCT, AND and the dispersion, mode, percentile, percent-rank and quartile reducers are #N/A,
// as are AGGREGATE's k-taking functions; SUMPRODUCT counts the cell as zero.
TEST(BuiltinsDynamicArray, ReducerReadsGroupCellByItsRule) {
  const std::string na = "error " + std::to_string(static_cast<int>(ErrorCode::NA));
  for (const char* shape : {"SEQUENCE(1,3)", "SEQUENCE(3)"}) {
    const std::string grid = std::string("GROUPBY({\"A\";\"B\"},{1;2},LAMBDA(v,") + shape + "),0,0)";
    const std::string column = "TAKE(" + grid + ",,-1)";
    const auto one = [](const std::string& f) { return ResultCells("=" + f); };
    const auto num = [](double d) { return std::vector<std::string>{std::to_string(d)}; };
    SCOPED_TRACE(shape);
    EXPECT_EQ(one("SUM(" + grid + ")"), num(12));
    EXPECT_EQ(one("COUNT(" + grid + ")"), num(6));
    EXPECT_EQ(one("COUNTA(" + grid + ")"), num(8));
    for (const char* fn : {"AVERAGE", "MAX", "MIN", "MEDIAN"}) {
      EXPECT_EQ(one(std::string(fn) + "(" + grid + ")"), std::vector<std::string>{na}) << fn;
    }
    EXPECT_EQ(one("PRODUCT(" + column + ")"), std::vector<std::string>{na});
    EXPECT_EQ(one("AND(" + column + ")"), std::vector<std::string>{na});
    EXPECT_EQ(one("SUMPRODUCT(" + column + ")"), num(0));
    for (const char* fn : {"STDEV", "VAR", "MODE", "SUMSQ", "AVERAGEA", "MAXA", "MINA"}) {
      EXPECT_EQ(one(std::string(fn) + "(" + grid + ")"), std::vector<std::string>{na}) << fn;
    }
    for (const char* call : {"LARGE(", "SMALL("}) {
      EXPECT_EQ(one(call + grid + ",1)"), std::vector<std::string>{na}) << call;
    }
    EXPECT_EQ(one("PERCENTILE(" + grid + ",0.5)"), std::vector<std::string>{na});
    EXPECT_EQ(one("OR(" + column + ")"), std::vector<std::string>{na});
    EXPECT_EQ(one("XOR(" + column + ")"), std::vector<std::string>{na});
  }
  const std::string grid = "GROUPBY({\"A\";\"B\"},{1;2},LAMBDA(v,SEQUENCE(3)),0,0)";
  for (const char* fn : {"STDEV.S", "STDEV.P", "STDEVP", "STDEVA", "STDEVPA", "VAR.S", "VAR.P", "VARP", "VARA", "VARPA",
                         "MODE.SNGL", "MODE.MULT", "GEOMEAN", "HARMEAN", "DEVSQ", "AVEDEV", "KURT", "SKEW", "SKEW.P"}) {
    EXPECT_EQ(ResultCells(std::string("=") + fn + "(" + grid + ")"), std::vector<std::string>{na}) << fn;
  }
  const std::pair<const char*, const char*> with_k[] = {
      {"PERCENTILE.INC", "0.5"}, {"PERCENTILE.EXC", "0.5"}, {"QUARTILE", "1"},
      {"QUARTILE.INC", "1"},     {"QUARTILE.EXC", "1"},     {"TRIMMEAN", "0.2"},
      {"PERCENTRANK", "1"},      {"PERCENTRANK.INC", "1"},  {"PERCENTRANK.EXC", "1"}};
  for (const auto& [fn, k] : with_k) {
    EXPECT_EQ(ResultCells(std::string("=") + fn + "(" + grid + "," + k + ")"), std::vector<std::string>{na}) << fn;
  }
  EXPECT_EQ(ResultCells("=PERCENTRANK(HSTACK(" + grid + ",{5;6}),1)"), std::vector<std::string>{na});
  // AGGREGATE's k-taking functions give #N/A under every option, error-ignoring ones included.
  for (const char* options : {"0", "1", "2", "3", "4", "5", "6", "7"}) {
    EXPECT_EQ(ResultCells(std::string("=AGGREGATE(14,") + options + "," + grid + ",1)"), std::vector<std::string>{na})
        << options;
  }
  const std::pair<const char*, const char*> by_function[] = {
      {"15", "1"}, {"16", "0.5"}, {"17", "1"}, {"18", "0.5"}, {"19", "1"}};
  for (const auto& [fn, k] : by_function) {
    EXPECT_EQ(ResultCells(std::string("=AGGREGATE(") + fn + ",6," + grid + "," + k + ")"), std::vector<std::string>{na})
        << fn;
  }
  const std::string value_error = "error " + std::to_string(static_cast<int>(ErrorCode::Value));
  for (const char* call : {"1,6,", "9,6,"}) {
    EXPECT_EQ(ResultCells(std::string("=AGGREGATE(") + call + grid + ")"), std::vector<std::string>{value_error})
        << call;
  }
}

// ISNUMBER, ISTEXT, ISNONTEXT, ISLOGICAL, ISNA, ISEVEN, ISODD, ISERROR, ISERR, ERROR.TYPE, N and T read a group cell
// as the group's top-left value, at each lifted position too.
TEST(BuiltinsDynamicArray, ErrorFamilyReadsGroupCellTopLeft) {
  const std::string na = "error " + std::to_string(static_cast<int>(ErrorCode::NA));
  const std::vector<std::string> one{std::to_string(1.0)};
  const std::vector<std::string> zero{std::to_string(0.0)};
  for (const char* shape : {"SEQUENCE(1,3)", "SEQUENCE(3)"}) {
    const std::string grid = std::string("GROUPBY({\"A\";\"B\"},{1;2},LAMBDA(v,") + shape + "),0,0)";
    const std::string cell = "TAKE(" + grid + ",1,-1)";
    SCOPED_TRACE(shape);
    EXPECT_EQ(ResultCells("=--ISNUMBER(" + cell + ")"), one);
    EXPECT_EQ(ResultCells("=--ISERROR(" + cell + ")"), zero);
    EXPECT_EQ(ResultCells("=--ISERR(" + cell + ")"), zero);
    EXPECT_EQ(ResultCells("=ERROR.TYPE(" + cell + ")"), std::vector<std::string>{na});
    EXPECT_EQ(ResultCells("=SUMPRODUCT(--ISERROR(" + grid + "))"), zero);
    EXPECT_EQ(ResultCells("=--ISTEXT(" + cell + ")"), zero);
    EXPECT_EQ(ResultCells("=--ISEVEN(" + cell + ")"), zero);
    EXPECT_EQ(ResultCells("=--ISODD(" + cell + ")"), one);
    EXPECT_EQ(ResultCells("=N(" + cell + ")"), one);
    EXPECT_EQ(ResultCells("=LEN(T(" + cell + "))"), zero);
  }
  const std::string text_cell = "TAKE(GROUPBY({\"A\";\"B\"},{1;2},LAMBDA(v,{\"x\",\"y\"}),0,0),1,-1)";
  EXPECT_EQ(ResultCells("=--ISTEXT(" + text_cell + ")"), one);
  EXPECT_EQ(ResultCells("=--ISNONTEXT(" + text_cell + ")"), zero);
  const std::string bool_cell = "TAKE(GROUPBY({\"A\";\"B\"},{1;2},LAMBDA(v,{TRUE,1}),0,0),1,-1)";
  EXPECT_EQ(ResultCells("=--ISLOGICAL(" + bool_cell + ")"), one);
  const std::string error_cell = "TAKE(GROUPBY({\"A\";\"B\"},{1;2},LAMBDA(v,{#N/A,1}),0,0),1,-1)";
  EXPECT_EQ(ResultCells("=--ISNA(" + error_cell + ")"), one);
}

// A negative dimension is #VALUE! ahead of a zero one; a zero dimension is #CALC! ahead of RANDARRAY's bounds.
TEST(BuiltinsDynamicArray, NegativeDimensionOutranksZeroAndZeroOutranksBounds) {
  const std::string value_error = "error " + std::to_string(static_cast<int>(ErrorCode::Value));
  const std::string calc_error = "error " + std::to_string(static_cast<int>(ErrorCode::Calc));
  EXPECT_EQ(ResultCells("=SEQUENCE(0,-1)"), (std::vector<std::string>{value_error}));
  EXPECT_EQ(ResultCells("=RANDARRAY(0,-1)"), (std::vector<std::string>{value_error}));
  EXPECT_EQ(ResultCells("=SEQUENCE(1,0)"), (std::vector<std::string>{calc_error}));
  EXPECT_EQ(ResultCells("=RANDARRAY(1,0)"), (std::vector<std::string>{calc_error}));
  EXPECT_EQ(ResultCells("=RANDARRAY(0.5)"), (std::vector<std::string>{calc_error}));
  EXPECT_EQ(ResultCells("=RANDARRAY(0,1,5,2)"), (std::vector<std::string>{calc_error}));
  EXPECT_EQ(ResultCells("=RANDARRAY(-1)"), (std::vector<std::string>{value_error}));
}

// A blank dimension reads as zero: the cell saves the empty-array #CALC!, subType 3.
TEST(BuiltinsDynamicArray, ZeroDimensionSavesTheEmptyArrayDetail) {
  Workbook wb = Workbook::create();
  const char* formulas[] = {"=SEQUENCE(Z1)", "=SEQUENCE(1,Z1)", "=RANDARRAY(Z1)", "=RANDARRAY(1,Z1)"};
  for (std::uint32_t i = 0; i < std::size(formulas); ++i) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 2U * i, 0U, formulas[i]))) << formulas[i];
  }
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  for (std::uint32_t i = 0; i < std::size(formulas); ++i) {
    SCOPED_TRACE(formulas[i]);
    const Value v = wb.sheet(0U).resolve_cell_value(2U * i, 0U);
    ASSERT_TRUE(v.is_error());
    EXPECT_EQ(v.as_error(), ErrorCode::Calc);
    const std::optional<CellErrorDetail> detail = wb.sheet(0U).error_detail_at(2U * i, 0U);
    ASSERT_TRUE(detail.has_value());
    EXPECT_EQ(detail->shape, CellErrorDetail::Shape::kSubType);
    EXPECT_EQ(detail->sub_type, 3U);
  }
}

}  // namespace
}  // namespace eval
}  // namespace formulon
