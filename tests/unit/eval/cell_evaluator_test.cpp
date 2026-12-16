//
// Unit tests for `evaluate_cell_for_recalc`. The function is exercised
// indirectly through `Workbook::recalc` (the recalc engine and the
// scheduler both route through it), but a handful of direct tests guard
// the small surface — formula-text empty, parser failure, error
// propagation, and the array-spill commit branch — that the indirect
// coverage exercises only by happy accident.

#include "eval/cell_evaluator.h"

#include <atomic>
#include <cstdint>
#include <memory>
#include <utility>

#include "cell.h"
#include "eval/builtin_names.h"
#include "eval/function_registry.h"
#include "formula_tree.h"
#include "gtest/gtest.h"
#include "sheet.h"
#include "test_eval_helpers.h"
#include "utils/arena.h"
#include "value.h"
#include "workbook.h"

namespace formulon::eval {
namespace {

// Builds a workbook with a single sheet named "Sheet1" and exposes it
// for direct mutation. Mirrors the helper used by `recalc_engine_test`.
Workbook MakeWorkbookWithSheet() {
  Workbook wb = Workbook::create();
  return wb;
}

TEST(EvaluateCellForRecalc, BarePrefixIsStripped) {
  // Confirms `strip_formula_prefix` is wired through the helper: a
  // formula stored with the leading `=` parses identically to one
  // stored without (the writer is inconsistent across paths).
  Workbook wb = MakeWorkbookWithSheet();
  Sheet& sheet = wb.sheet(0U);
  Cell cell;
  cell.formula_text = "=1+2";

  Arena arena;
  const Value v = evaluate_cell_for_recalc(wb, sheet, cell, /*row=*/0U, /*col=*/0U, default_registry(), arena).value;
  ASSERT_TRUE(v.is_number());
  EXPECT_DOUBLE_EQ(v.as_number(), 3.0);
}

TEST(EvaluateCellForRecalc, StagingHandsOverTheKeptTreeWhichIsEvaluatedInPlaceOfTheText) {
  Workbook wb = MakeWorkbookWithSheet();
  Sheet& sheet = wb.sheet(0U);
  const auto ledger = std::make_shared<std::atomic<std::size_t>>(0U);
  Arena kept_arena(256U);
  const parser::AstNode* kept_root = parse_formula_entry("1+2", kept_arena);
  sheet.set_cell_formula(0U, 0U, "=1+2", FormulaTree::keep(std::move(kept_arena), kept_root, ledger, SIZE_MAX));

  Cell staged;
  const parser::AstNode* tree = nullptr;
  ASSERT_TRUE(stage_formula_cell(sheet, 0U, 0U, staged, &tree));
  EXPECT_EQ(tree, kept_root);

  // A tree that disagrees with the text shows which one is evaluated.
  Arena other_arena(256U);
  EvaluateCellOptions opts;
  opts.tree = parse_formula_entry("5", other_arena);
  Arena arena;
  const Value v = evaluate_cell_for_recalc(wb, sheet, staged, 0U, 0U, default_registry(), arena, opts).value;
  ASSERT_TRUE(v.is_number());
  EXPECT_DOUBLE_EQ(v.as_number(), 5.0);
}

TEST(EvaluateCellForRecalc, ParseFailureSurfacesNameError) {
  // An empty formula text is the documented parser-failure case (no
  // expression to consume). Should surface #NAME? to mirror
  // `EvalContext::resolve_ref`.
  Workbook wb = MakeWorkbookWithSheet();
  Sheet& sheet = wb.sheet(0U);
  Cell cell;
  cell.formula_text = "=";  // strip leaves an empty string

  Arena arena;
  const Value v = evaluate_cell_for_recalc(wb, sheet, cell, 0U, 0U, default_registry(), arena).value;
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Name);
}

TEST(EvaluateCellForRecalc, QualifiedBuiltinCallFailsLikeAParseError) {
  // Excel refuses a sheet-qualified built-in call at entry; stored text that
  // bypassed that check must not evaluate either.
  Workbook wb = MakeWorkbookWithSheet();
  Sheet& sheet = wb.sheet(0U);
  Cell cell;
  cell.formula_text = "=Sheet1!SUM(1)+1";

  Arena arena;
  const Value v = evaluate_cell_for_recalc(wb, sheet, cell, 0U, 0U, default_registry(), arena).value;
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Name);
}

TEST(EvaluateCellForRecalc, ErrorPropagatesFromExpression) {
  // Division by zero inside the expression must propagate verbatim;
  // the helper should not swallow or rewrite Excel-visible errors.
  Workbook wb = MakeWorkbookWithSheet();
  Sheet& sheet = wb.sheet(0U);
  Cell cell;
  cell.formula_text = "=1/0";

  Arena arena;
  const Value v = evaluate_cell_for_recalc(wb, sheet, cell, 0U, 0U, default_registry(), arena).value;
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(EvaluateCellForRecalc, ArrayResultSpillsAndReturnsAnchor) {
  // SEQUENCE returns an Array at the top level; the helper should
  // commit the spill via `dispatch_array_result` and surface the
  // anchor scalar (the first cell of the spill region).
  Workbook wb = test::mac_workbook();
  Sheet& sheet = wb.sheet(0U);
  Cell cell;
  cell.formula_text = "=SEQUENCE(3)";

  Arena arena;
  const Value v = evaluate_cell_for_recalc(wb, sheet, cell, /*row=*/0U, /*col=*/0U, default_registry(), arena).value;
  // Anchor scalar is the first SEQUENCE element (1).
  ASSERT_TRUE(v.is_number()) << "SEQUENCE anchor should be the first element";
  EXPECT_DOUBLE_EQ(v.as_number(), 1.0);

  // The spill region must exist on the sheet anchored at (0, 0).
  const SpillRegion* region = sheet.spill_region_at_anchor(0U, 0U);
  ASSERT_NE(region, nullptr);
  EXPECT_EQ(region->rows, 3U);
  EXPECT_EQ(region->cols, 1U);
}

TEST(EvaluateCellForRecalc, FormulaCellReadTakesTheCachedValueInsteadOfRecursing) {
  // The EvalContext this helper builds carries no EvalState, so a formula
  // reference resolves to the referenced cell's cached value rather than
  // recursing into its formula text. Set A1's cached value to 7 and
  // evaluate `=A1+1` at A2 — should yield 8.
  Workbook wb = MakeWorkbookWithSheet();
  Sheet& sheet = wb.sheet(0U);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 0U, Value::number(7.0))));

  Cell cell;
  cell.formula_text = "=A1+1";

  EvaluateCellOptions opts;
  Arena arena;
  const Value v =
      evaluate_cell_for_recalc(wb, sheet, cell, /*row=*/1U, /*col=*/0U, default_registry(), arena, opts).value;
  ASSERT_TRUE(v.is_number());
  EXPECT_DOUBLE_EQ(v.as_number(), 8.0);
}

}  // namespace
}  // namespace formulon::eval
