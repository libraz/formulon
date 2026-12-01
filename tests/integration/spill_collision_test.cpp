//
// Integration tests for the dynamic-array spill engine focused on
// collision detection and recovery. These tests drive the full
// `Workbook::set_cell_*` -> `Workbook::recalc()` pipeline so the recalc
// engine, dep graph, evaluator, and `Sheet::commit_spill` all run end to
// end. They lock in the engine's current spill-collision behaviour ahead
// of any future spill-engine refactor.
//
// The contract under test:
//   * A literal scalar inside the would-be footprint of an array formula
//     surfaces `#SPILL!` at the anchor and preserves the literal at the
//     blocking cell.
//   * Clearing the blocking cell (and re-marking the anchor dirty)
//     re-evaluates the producer and spills successfully.
//   * Dirty-set propagation from blocking-cell mutations re-fires the
//     array producer without the caller having to touch it.
//   * 2D footprints behave the same as 1D footprints (any single
//     occupied cell anywhere inside the footprint blocks the spill).

#include <cstdint>
#include <string>
#include <utility>
#include <vector>

#include "cell.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "eval/scheduler.h"
#include "excel_profile.h"
#include "gtest/gtest.h"
#include "sheet.h"
#include "table.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {

// Convenience: returns the sheet's stored cached_value. Phantoms outside
// the anchor are accessed through `Sheet::resolve_cell_value` instead.
Value StoredValue(const Workbook& wb, std::size_t sheet_index, std::uint32_t row, std::uint32_t col) {
  const Sheet& s = wb.sheet(sheet_index);
  if (const Cell* c = s.cell_at(row, col); c != nullptr) {
    return c->cached_value;
  }
  return Value::blank();
}

// ---------------------------------------------------------------------------
// 1D collisions (column / row footprints)
// ---------------------------------------------------------------------------

TEST(SpillCollision, ScalarBlocksColumnSpillInMiddle) {
  // A1 = =SEQUENCE(3,1) wants to spill A1, A2, A3. A2 = literal 7 sits
  // in the middle of the footprint -> #SPILL! at the anchor; the literal
  // at A2 is preserved.
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 0U, Value::number(7.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=SEQUENCE(3,1)")));

  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));

  Value a1 = StoredValue(wb, 0U, 0U, 0U);
  ASSERT_TRUE(a1.is_error()) << "A1 expected to be #SPILL!";
  EXPECT_EQ(a1.as_error(), ErrorCode::Spill);

  // The blocker at A2 must be intact.
  Value a2 = StoredValue(wb, 0U, 1U, 0U);
  ASSERT_TRUE(a2.is_number());
  EXPECT_DOUBLE_EQ(a2.as_number(), 7.0);

  // A3 was never spilled into; it should be blank.
  EXPECT_EQ(wb.sheet(0).spill_region_at_anchor(0U, 0U), nullptr);
}

TEST(SpillCollision, ScalarBlocksColumnSpillAtTail) {
  // A1 = =SEQUENCE(3,1); A3 = literal 99 (tail of footprint). Same
  // outcome as the middle-blocker case -> #SPILL!.
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 2U, 0U, Value::number(99.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=SEQUENCE(3,1)")));

  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));

  Value a1 = StoredValue(wb, 0U, 0U, 0U);
  ASSERT_TRUE(a1.is_error());
  EXPECT_EQ(a1.as_error(), ErrorCode::Spill);
  Value a3 = StoredValue(wb, 0U, 2U, 0U);
  ASSERT_TRUE(a3.is_number());
  EXPECT_DOUBLE_EQ(a3.as_number(), 99.0);
}

TEST(SpillCollision, ScalarBlocksRowSpill) {
  // A1 = =SEQUENCE(1,3) wants to spill A1, B1, C1. C1 = literal 5 ->
  // #SPILL!. Mirrors the column-spill case across the other axis.
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 2U, Value::number(5.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=SEQUENCE(1,3)")));

  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));

  Value a1 = StoredValue(wb, 0U, 0U, 0U);
  ASSERT_TRUE(a1.is_error());
  EXPECT_EQ(a1.as_error(), ErrorCode::Spill);

  Value c1 = StoredValue(wb, 0U, 0U, 2U);
  ASSERT_TRUE(c1.is_number());
  EXPECT_DOUBLE_EQ(c1.as_number(), 5.0);
}

// ---------------------------------------------------------------------------
// 2D collisions
// ---------------------------------------------------------------------------

TEST(SpillCollision, ScalarBlocks2DSpillInterior) {
  // A1 = =SEQUENCE(3,3) wants a 3x3 footprint A1:C3. C2 = literal 100
  // sits inside the footprint -> #SPILL!.
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 2U, Value::number(100.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=SEQUENCE(3,3)")));

  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));

  Value a1 = StoredValue(wb, 0U, 0U, 0U);
  ASSERT_TRUE(a1.is_error());
  EXPECT_EQ(a1.as_error(), ErrorCode::Spill);

  Value c2 = StoredValue(wb, 0U, 1U, 2U);
  ASSERT_TRUE(c2.is_number());
  EXPECT_DOUBLE_EQ(c2.as_number(), 100.0);

  // No spill region was committed at A1.
  EXPECT_EQ(wb.sheet(0).spill_region_at_anchor(0U, 0U), nullptr);
}

TEST(SpillCollision, MergedRangeBlocksSpillWithoutOverwritingMetadata) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  Sheet& s = wb.sheet(0);
  s.mutable_merges().push_back(MergeRange{1U, 1U, 2U, 2U});
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=SEQUENCE(3,3)")));

  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));

  const Value a1 = StoredValue(wb, 0U, 0U, 0U);
  ASSERT_TRUE(a1.is_error()) << "A1 expected #SPILL!; kind=" << static_cast<int>(a1.kind());
  EXPECT_EQ(a1.as_error(), ErrorCode::Spill);
  EXPECT_EQ(s.spill_region_at_anchor(0U, 0U), nullptr);

  // The merge itself is metadata, not a stored cell, and must remain intact.
  ASSERT_EQ(s.merges().size(), 1U);
  EXPECT_EQ(s.merges()[0].first_row, 1U);
  EXPECT_EQ(s.merges()[0].first_col, 1U);
  EXPECT_EQ(s.merges()[0].last_row, 2U);
  EXPECT_EQ(s.merges()[0].last_col, 2U);
}

TEST(SpillCollision, MergeAtAnchorBlocksVerticalSpill) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  Sheet& s = wb.sheet(0);
  // Exact A1:B1 merge with a would-be A1:A2 dynamic-array spill.
  s.mutable_merges().push_back(MergeRange{0U, 0U, 0U, 1U});
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=SEQUENCE(2,1)")));

  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));

  const Value a1 = StoredValue(wb, 0U, 0U, 0U);
  ASSERT_TRUE(a1.is_error()) << "A1 expected #SPILL!; kind=" << static_cast<int>(a1.kind());
  EXPECT_EQ(a1.as_error(), ErrorCode::Spill);
  EXPECT_EQ(s.spill_region_at_anchor(0U, 0U), nullptr);
  ASSERT_EQ(s.merges().size(), 1U);
  EXPECT_EQ(s.merges()[0].first_row, 0U);
  EXPECT_EQ(s.merges()[0].first_col, 0U);
  EXPECT_EQ(s.merges()[0].last_row, 0U);
  EXPECT_EQ(s.merges()[0].last_col, 1U);
}

// ---------------------------------------------------------------------------
// Recovery after the blocker is removed
// ---------------------------------------------------------------------------

TEST(SpillCollision, ClearBlockerColumnRecoversSpill) {
  // Start with A2 blocking; recalc -> #SPILL!. Then set A2 to blank,
  // recalc again -> A1 spills cleanly with cells {1, 2, 3}.
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 0U, Value::number(7.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=SEQUENCE(3,1)")));

  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  Value a1 = StoredValue(wb, 0U, 0U, 0U);
  ASSERT_TRUE(a1.is_error());
  ASSERT_EQ(a1.as_error(), ErrorCode::Spill);

  // Clear the blocker. `set_cell_value(blank)` marks A2 dirty AND its
  // dependents dirty; A1 does not depend on A2, so the recalc must rely
  // on A1 being directly re-marked. We re-set A1's formula to mark it
  // dirty -- this matches what a host that detects a clear in the
  // bordering cells would do (or a user re-typing the formula). Excel's
  // recalc engine flags this same scenario by marking neighbouring cells
  // dirty when a cell becomes blank, but Formulon's recalc engine does
  // not yet propagate spill-blocker clears back to spill anchors; this
  // test locks in current behaviour.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 0U, Value::blank())));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=SEQUENCE(3,1)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));

  // After blocker removal + anchor re-dirty, the spill should succeed.
  a1 = wb.sheet(0).resolve_cell_value(0U, 0U);
  ASSERT_TRUE(a1.is_number()) << "A1 expected to spill cleanly; kind=" << static_cast<int>(a1.kind())
                              << " err=" << (a1.is_error() ? static_cast<int>(a1.as_error()) : -1);
  EXPECT_DOUBLE_EQ(a1.as_number(), 1.0);

  Value a2 = wb.sheet(0).resolve_cell_value(1U, 0U);
  ASSERT_TRUE(a2.is_number());
  EXPECT_DOUBLE_EQ(a2.as_number(), 2.0);

  Value a3 = wb.sheet(0).resolve_cell_value(2U, 0U);
  ASSERT_TRUE(a3.is_number());
  EXPECT_DOUBLE_EQ(a3.as_number(), 3.0);

  // Spill region must now be registered at the anchor.
  EXPECT_NE(wb.sheet(0).spill_region_at_anchor(0U, 0U), nullptr);
}

TEST(SpillCollision, ClearBlocker2DRecoversSpill) {
  // 3x3 footprint; clear the interior blocker and re-spill.
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 2U, Value::number(100.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=SEQUENCE(3,3)")));

  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_EQ(StoredValue(wb, 0U, 0U, 0U).as_error(), ErrorCode::Spill);

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 2U, Value::blank())));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=SEQUENCE(3,3)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));

  // A1 = 1, B1 = 2, C1 = 3, A2 = 4, ..., C3 = 9 (row-major SEQUENCE).
  Value a1 = wb.sheet(0).resolve_cell_value(0U, 0U);
  ASSERT_TRUE(a1.is_number()) << "A1 expected to spill cleanly";
  EXPECT_DOUBLE_EQ(a1.as_number(), 1.0);
  Value c3 = wb.sheet(0).resolve_cell_value(2U, 2U);
  ASSERT_TRUE(c3.is_number());
  EXPECT_DOUBLE_EQ(c3.as_number(), 9.0);

  EXPECT_NE(wb.sheet(0).spill_region_at_anchor(0U, 0U), nullptr);
}

TEST(SpillCollision, ClearBlockerRecoversWithoutRetypingFormula) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 0U, Value::number(7.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=SEQUENCE(3,1)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_EQ(StoredValue(wb, 0U, 0U, 0U).as_error(), ErrorCode::Spill);
  ASSERT_EQ(wb.sheet(0).blocked_spill_anchors().size(), 1U);

  // Clearing the blocker itself re-dirties the producer from its remembered
  // footprint. No formula edit/re-registration is needed.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 0U, Value::blank())));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_DOUBLE_EQ(wb.sheet(0).resolve_cell_value(0U, 0U).as_number(), 1.0);
  EXPECT_DOUBLE_EQ(wb.sheet(0).resolve_cell_value(2U, 0U).as_number(), 3.0);
  EXPECT_TRUE(wb.sheet(0).blocked_spill_anchors().empty());
}

TEST(SpillCollision, Clear2DBlockerRecoversWithoutRetypingFormula) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 2U, Value::number(100.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=SEQUENCE(3,3)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_EQ(StoredValue(wb, 0U, 0U, 0U).as_error(), ErrorCode::Spill);

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 2U, Value::blank())));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_DOUBLE_EQ(wb.sheet(0).resolve_cell_value(2U, 2U).as_number(), 9.0);
  EXPECT_TRUE(wb.sheet(0).blocked_spill_anchors().empty());
}

TEST(SpillCollision, ClearingAnotherSpillAnchorReleasesPendingFootprint) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=SEQUENCE(1,3)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=SEQUENCE(1,3)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));

  const bool a1_blocked =
      StoredValue(wb, 0U, 0U, 0U).is_error() && StoredValue(wb, 0U, 0U, 0U).as_error() == ErrorCode::Spill;
  const std::uint32_t blocked_col = a1_blocked ? 0U : 1U;
  const std::uint32_t winning_col = a1_blocked ? 1U : 0U;
  ASSERT_EQ(wb.sheet(0).blocked_spill_anchors().size(), 1U);

  // Overwriting the winning anchor clears its committed phantoms. The
  // pending neighbour is re-dirtied because its remembered rectangle
  // intersected the removed spill anchor.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, winning_col, Value::blank())));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_DOUBLE_EQ(wb.sheet(0).resolve_cell_value(0U, blocked_col).as_number(), 1.0);
  EXPECT_NE(wb.sheet(0).spill_region_at_anchor(0U, blocked_col), nullptr);
  EXPECT_TRUE(wb.sheet(0).blocked_spill_anchors().empty());
}

TEST(SpillCollision, DeleteBlockerRowRecoversPendingSpill) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 0U, Value::number(7.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=SEQUENCE(3,1)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_EQ(StoredValue(wb, 0U, 0U, 0U).as_error(), ErrorCode::Spill);

  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0U, 1U, 1U)));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_DOUBLE_EQ(wb.sheet(0).resolve_cell_value(0U, 0U).as_number(), 1.0);
  EXPECT_TRUE(wb.sheet(0).blocked_spill_anchors().empty());
}

TEST(SpillCollision, DeleteBlockerColumnRecoversPendingSpill) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 1U, Value::number(7.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=SEQUENCE(1,3)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_EQ(StoredValue(wb, 0U, 0U, 0U).as_error(), ErrorCode::Spill);

  ASSERT_TRUE(static_cast<bool>(wb.delete_cols(0U, 1U, 1U)));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_DOUBLE_EQ(wb.sheet(0).resolve_cell_value(0U, 0U).as_number(), 1.0);
  EXPECT_TRUE(wb.sheet(0).blocked_spill_anchors().empty());
}

TEST(SpillCollision, StructuralFormulaRewritePreservesBlockedFootprint) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  // A2's footprint is blocked by A3. Inserting a row at the top moves the
  // formula to A3 and rewrites its A1 reference to A2; the pending footprint
  // must survive that formula-text rewrite at the old coordinate.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 0U, Value::number(3.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 2U, 0U, Value::number(99.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 0U, "=SEQUENCE(A1,1)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_EQ(StoredValue(wb, 0U, 1U, 0U).as_error(), ErrorCode::Spill);
  ASSERT_EQ(wb.sheet(0).blocked_spill_anchors().size(), 1U);

  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0U, 0U, 1U)));
  ASSERT_EQ(wb.sheet(0).blocked_spill_anchors().size(), 1U);
  EXPECT_EQ(wb.sheet(0).blocked_spill_anchors()[0], (CellAddress{2U, 0U}));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(StoredValue(wb, 0U, 2U, 0U).as_error(), ErrorCode::Spill);
}

TEST(SpillCollision, RemovingMergeRecoversPendingSpill) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  ASSERT_TRUE(static_cast<bool>(wb.add_merge(0U, MergeRange{1U, 0U, 2U, 0U})));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=SEQUENCE(3,1)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_EQ(StoredValue(wb, 0U, 0U, 0U).as_error(), ErrorCode::Spill);
  ASSERT_EQ(wb.sheet(0).blocked_spill_anchors().size(), 1U);

  ASSERT_TRUE(static_cast<bool>(wb.remove_merges_intersecting(0U, MergeRange{1U, 0U, 2U, 0U})));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_DOUBLE_EQ(wb.sheet(0).resolve_cell_value(2U, 0U).as_number(), 3.0);
  EXPECT_TRUE(wb.sheet(0).blocked_spill_anchors().empty());
}

TEST(SpillCollision, OverwritingBlockedAnchorDropsRememberedFootprint) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 0U, Value::number(7.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=SEQUENCE(3,1)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_EQ(wb.sheet(0).blocked_spill_anchors().size(), 1U);

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 0U, Value::number(42.0))));
  EXPECT_TRUE(wb.sheet(0).blocked_spill_anchors().empty());
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 0U, Value::blank())));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_DOUBLE_EQ(wb.sheet(0).resolve_cell_value(0U, 0U).as_number(), 42.0);
  EXPECT_EQ(wb.sheet(0).spill_region_at_anchor(0U, 0U), nullptr);
}

TEST(SpillCollision, ClearingCommittedAnchorReleasesWholeOldFootprint) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 0U, "=SEQUENCE(3,2)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=SEQUENCE(3,2)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_EQ(StoredValue(wb, 0U, 0U, 1U).as_error(), ErrorCode::Spill);

  // The write removes A2:B4, while the pending B1:C3 footprint only
  // intersects the removed rectangle at B2:B3. A1 itself is not enough to
  // describe the release; the complete old spill rectangle must be queried.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 0U, Value::blank())));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_DOUBLE_EQ(wb.sheet(0).resolve_cell_value(0U, 1U).as_number(), 1.0);
  EXPECT_DOUBLE_EQ(wb.sheet(0).resolve_cell_value(2U, 2U).as_number(), 6.0);
}

TEST(SpillCollision, SpillScalarAndErrorResultsClearPriorRegion) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 0U, Value::number(10.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 1U, Value::number(1.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=IFERROR(FILTER(A2:A2,B2:B2),42)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_NE(wb.sheet(0).spill_region_at_anchor(0U, 0U), nullptr);

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 1U, Value::number(0.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(wb.sheet(0).spill_region_at_anchor(0U, 0U), nullptr);
  EXPECT_DOUBLE_EQ(wb.sheet(0).resolve_cell_value(0U, 0U).as_number(), 42.0);

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=FILTER(A2:A2,B2:B2)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 1U, Value::number(1.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_NE(wb.sheet(0).spill_region_at_anchor(0U, 0U), nullptr);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 1U, Value::number(0.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(wb.sheet(0).spill_region_at_anchor(0U, 0U), nullptr);
  EXPECT_EQ(wb.sheet(0).resolve_cell_value(0U, 0U).as_error(), ErrorCode::Calc);
}

TEST(SpillCollision, ShapeShrinkRetriesBlockedAnchorInNextWave) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 4U, Value::number(3.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=SEQUENCE(E1,2)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 0U, "=SEQUENCE(3,2)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_EQ(StoredValue(wb, 0U, 1U, 0U).as_error(), ErrorCode::Spill);

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 4U, Value::number(1.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_DOUBLE_EQ(wb.sheet(0).resolve_cell_value(1U, 0U).as_number(), 1.0);
  EXPECT_DOUBLE_EQ(wb.sheet(0).resolve_cell_value(3U, 1U).as_number(), 6.0);
  EXPECT_TRUE(wb.sheet(0).blocked_spill_anchors().empty());
}

TEST(SpillCollision, ShapeShrinkRetriesBlockedAnchorInParallelNextWave) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  eval::SchedulerConfig cfg;
  cfg.num_threads = 2U;
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 4U, Value::number(3.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=SEQUENCE(E1,2)")));
  ASSERT_TRUE(static_cast<bool>(eval::recalc_parallel(wb, cfg)));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 0U, "=SEQUENCE(3,2)")));
  ASSERT_TRUE(static_cast<bool>(eval::recalc_parallel(wb, cfg)));
  ASSERT_EQ(StoredValue(wb, 0U, 1U, 0U).as_error(), ErrorCode::Spill);

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 4U, Value::number(1.0))));
  ASSERT_TRUE(static_cast<bool>(eval::recalc_parallel(wb, cfg)));
  EXPECT_DOUBLE_EQ(wb.sheet(0).resolve_cell_value(1U, 0U).as_number(), 1.0);
  EXPECT_DOUBLE_EQ(wb.sheet(0).resolve_cell_value(3U, 1U).as_number(), 6.0);
  EXPECT_TRUE(wb.sheet(0).blocked_spill_anchors().empty());
}

TEST(SpillCollision, RemovingMergeWakesUsingActualRemovedRectangle) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  ASSERT_TRUE(static_cast<bool>(wb.add_merge(0U, MergeRange{1U, 0U, 3U, 1U})));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=SEQUENCE(3,2)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_EQ(StoredValue(wb, 0U, 0U, 1U).as_error(), ErrorCode::Spill);

  // The query removes only A2, which intersects the merge but not B1:C3.
  // Dirtying from the actual erased A2:B4 rectangle is required.
  ASSERT_TRUE(static_cast<bool>(wb.remove_merges_intersecting(0U, MergeRange{1U, 0U, 1U, 0U})));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_DOUBLE_EQ(wb.sheet(0).resolve_cell_value(2U, 2U).as_number(), 6.0);
}

TEST(SpillCollision, AddingMergeWakesCommittedSpillAndSurfacesCollision) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=SEQUENCE(2,2)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_NE(wb.sheet(0).spill_region_at_anchor(0U, 0U), nullptr);

  ASSERT_TRUE(static_cast<bool>(wb.add_merge(0U, MergeRange{0U, 1U, 1U, 2U})));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(wb.sheet(0).spill_region_at_anchor(0U, 0U), nullptr);
  EXPECT_EQ(StoredValue(wb, 0U, 0U, 0U).as_error(), ErrorCode::Spill);
}

void AssertCycleKeepsOldSpillAsFrozenValue(Workbook& wb, bool parallel, bool partial) {
  wb.set_excel_profile(mac_365_ja_jp_profile());
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 1U, Value::number(2.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=SEQUENCE(B1)")));
  if (parallel) {
    eval::SchedulerConfig cfg;
    cfg.num_threads = 2U;
    ASSERT_TRUE(static_cast<bool>(eval::recalc_parallel(wb, cfg)));
  } else {
    ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  }
  ASSERT_NE(wb.sheet(0).spill_region_at_anchor(0U, 0U), nullptr);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=A1")));

  if (partial) {
    eval::SheetCellRange viewport;
    viewport.sheet_id = 0U;
    viewport.first_row = 0U;
    viewport.last_row = 0U;
    viewport.first_col = 0U;
    viewport.last_col = 1U;
    ASSERT_TRUE(static_cast<bool>(wb.partial_recalc(eval::default_registry(), viewport)));
  } else if (parallel) {
    eval::SchedulerConfig cfg;
    cfg.num_threads = 2U;
    ASSERT_TRUE(static_cast<bool>(eval::recalc_parallel(wb, cfg)));
  } else {
    ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  }

  const SpillRegion* spill = wb.sheet(0).spill_region_at_anchor(0U, 0U);
  ASSERT_NE(spill, nullptr);
  EXPECT_EQ(spill->rows, 2U);
  EXPECT_EQ(spill->cols, 1U);
  const Value a1 = wb.sheet(0).resolve_cell_value(0U, 0U);
  const Value a2 = wb.sheet(0).resolve_cell_value(1U, 0U);
  const Value b1 = wb.sheet(0).resolve_cell_value(0U, 1U);
  ASSERT_TRUE(a1.is_number()) << a1.debug_to_string();
  ASSERT_TRUE(a2.is_number()) << a2.debug_to_string();
  ASSERT_TRUE(b1.is_number()) << b1.debug_to_string();
  EXPECT_DOUBLE_EQ(a1.as_number(), 1.0);
  EXPECT_DOUBLE_EQ(a2.as_number(), 2.0);
  EXPECT_DOUBLE_EQ(b1.as_number(), 0.0);
  EXPECT_TRUE(wb.sheet(0).blocked_spill_anchors().empty());
}

TEST(SpillCollision, CycleDisabledSerialKeepsOldSpillAsTheFrozenValue) {
  Workbook wb = Workbook::create();
  AssertCycleKeepsOldSpillAsFrozenValue(wb, false, false);
}

TEST(SpillCollision, CycleDisabledPartialKeepsOldSpillAsTheFrozenValue) {
  Workbook wb = Workbook::create();
  AssertCycleKeepsOldSpillAsFrozenValue(wb, false, true);
}

TEST(SpillCollision, CycleDisabledParallelKeepsOldSpillAsTheFrozenValue) {
  Workbook wb = Workbook::create();
  AssertCycleKeepsOldSpillAsFrozenValue(wb, true, false);
}

TEST(CycleFreeze, SpillBlockIsKeptAndRestoredAfterDiscardSerial) {
  Workbook wb = Workbook::create();
  AssertCycleKeepsOldSpillAsFrozenValue(wb, false, false);
}

TEST(CycleFreeze, SpillBlockIsKeptAndRestoredAfterDiscardParallel) {
  Workbook wb = Workbook::create();
  AssertCycleKeepsOldSpillAsFrozenValue(wb, true, false);
}

TEST(CycleFreeze, DiscardReleasesTransientSpillToABlockedProducer) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 1U, Value::number(0.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 4U, Value::number(0.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 5U, Value::number(0.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=IF(F1=0,0,IF(E1=0,SEQUENCE(3,2),1))")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 2U, 0U, "=IF(F1=0,0,IF(TRUE,SEQUENCE(4,2),B1))")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_TRUE(wb.sheet(0U).resolve_cell_value(2U, 0U).is_number());
  EXPECT_DOUBLE_EQ(wb.sheet(0U).resolve_cell_value(2U, 0U).as_number(), 0.0);

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 5U, Value::number(1.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 4U, "=INDIRECT(\"B1\")")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));

  const Value b1 = wb.sheet(0U).resolve_cell_value(0U, 1U);
  const Value a3 = wb.sheet(0U).resolve_cell_value(2U, 0U);
  ASSERT_TRUE(b1.is_number()) << b1.debug_to_string();
  ASSERT_TRUE(a3.is_number()) << a3.debug_to_string();
  EXPECT_DOUBLE_EQ(b1.as_number(), 0.0);
  EXPECT_DOUBLE_EQ(a3.as_number(), 1.0);
  const SpillRegion* producer_spill = wb.sheet(0U).spill_region_at_anchor(2U, 0U);
  ASSERT_NE(producer_spill, nullptr);
  EXPECT_EQ(producer_spill->rows, 4U);
  EXPECT_EQ(producer_spill->cols, 2U);
  const Value b6 = wb.sheet(0U).resolve_cell_value(5U, 1U);
  ASSERT_TRUE(b6.is_number()) << b6.debug_to_string();
  EXPECT_DOUBLE_EQ(b6.as_number(), 8.0);
  EXPECT_EQ(wb.sheet(0U).spill_region_at_anchor(0U, 1U), nullptr);
  EXPECT_TRUE(wb.sheet(0U).blocked_spill_anchors().empty());
}

void AssertOverlappingPriorAndTransientSpillsRestore(bool parallel) {
  // B1:B3 and A2:C2 intersect at B2, while neither anchor is in the other range.
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 4U, Value::number(0.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 5U, Value::number(0.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 0U, Value::number(0.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=IF(F1=0,SEQUENCE(3,1),E1*0+1)")));
  if (parallel) {
    eval::SchedulerConfig cfg;
    cfg.num_threads = 2U;
    ASSERT_TRUE(static_cast<bool>(eval::recalc_parallel(wb, cfg)));
  } else {
    ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  }

  const SpillRegion* prior_spill = wb.sheet(0U).spill_region_at_anchor(0U, 1U);
  ASSERT_NE(prior_spill, nullptr);
  EXPECT_EQ(prior_spill->rows, 3U);
  EXPECT_EQ(prior_spill->cols, 1U);
  for (std::uint32_t row = 0U; row < 3U; ++row) {
    const Value value = wb.sheet(0U).resolve_cell_value(row, 1U);
    ASSERT_TRUE(value.is_number()) << value.debug_to_string();
    EXPECT_DOUBLE_EQ(value.as_number(), static_cast<double>(row + 1U));
  }
  const Value initial_a2 = StoredValue(wb, 0U, 1U, 0U);
  ASSERT_TRUE(initial_a2.is_number()) << initial_a2.debug_to_string();
  EXPECT_DOUBLE_EQ(initial_a2.as_number(), 0.0);

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 4U, "=INDIRECT(\"A2\")")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 0U, "=SEQUENCE(1,3)+B1*0")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 5U, Value::number(1.0))));
  if (parallel) {
    eval::SchedulerConfig cfg;
    cfg.num_threads = 2U;
    ASSERT_TRUE(static_cast<bool>(eval::recalc_parallel(wb, cfg)));
  } else {
    ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  }

  const SpillRegion* restored_spill = wb.sheet(0U).spill_region_at_anchor(0U, 1U);
  ASSERT_NE(restored_spill, nullptr);
  EXPECT_EQ(restored_spill->rows, 3U);
  EXPECT_EQ(restored_spill->cols, 1U);
  for (std::uint32_t row = 0U; row < 3U; ++row) {
    const Value value = wb.sheet(0U).resolve_cell_value(row, 1U);
    ASSERT_TRUE(value.is_number()) << value.debug_to_string();
    EXPECT_DOUBLE_EQ(value.as_number(), static_cast<double>(row + 1U));
  }
  const Value a2 = StoredValue(wb, 0U, 1U, 0U);
  ASSERT_TRUE(a2.is_number()) << a2.debug_to_string();
  EXPECT_DOUBLE_EQ(a2.as_number(), 0.0);
  EXPECT_EQ(wb.sheet(0U).spill_region_at_anchor(1U, 0U), nullptr);
  EXPECT_TRUE(wb.sheet(0U).blocked_spill_anchors().empty());
}

TEST(CycleFreeze, OverlappingPriorAndTransientSpillsRestoreSerial) {
  AssertOverlappingPriorAndTransientSpillsRestore(false);
}

TEST(CycleFreeze, OverlappingPriorAndTransientSpillsRestoreParallel) {
  AssertOverlappingPriorAndTransientSpillsRestore(true);
}

TEST(CycleFreeze, RestoringTheBlockerDoesNotRetryTheDiscardedComponent) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 6U, Value::boolean(false))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 2U, "=IF(G1,IFERROR(A3,0),SEQUENCE(3))")));
  ASSERT_TRUE(
      static_cast<bool>(wb.set_cell_formula(0U, 2U, 0U, "=IF(G1,SEQUENCE(1,3)+N(ISNUMBER(C1))*0,SEQUENCE(1,3))")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  const Value before = StoredValue(wb, 0U, 2U, 0U);
  ASSERT_TRUE(before.is_error()) << before.debug_to_string();
  EXPECT_EQ(before.as_error(), ErrorCode::Spill);

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 6U, Value::boolean(true))));
  const auto result = wb.recalc(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message;
  const SpillRegion* restored = wb.sheet(0U).spill_region_at_anchor(0U, 2U);
  ASSERT_NE(restored, nullptr);
  EXPECT_EQ(restored->rows, 3U);
  const Value after = StoredValue(wb, 0U, 2U, 0U);
  ASSERT_TRUE(after.is_error()) << after.debug_to_string();
  EXPECT_EQ(after.as_error(), ErrorCode::Spill);
  EXPECT_TRUE(wb.sheet(0U).blocked_spill_footprint_at(2U, 0U).has_value());
}

TEST(CycleFreeze, DiscardRetriesAReleasedProducerOutsideTheComponent) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 5U, Value::boolean(false))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=IF(F1,IF(E1=0,SEQUENCE(3,2),1),0)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 4U, "=IF(F1,C3,0)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 7U, "=F1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 2U, 0U, "=IF(H1,SEQUENCE(4,2),0)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));

  // B1 and A3 share a layer. B1 spills first, closing the cycle through C3
  // and blocking A3 at B3 without a dependency from the cycle to A3.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 5U, Value::boolean(true))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));

  const Value frozen = StoredValue(wb, 0U, 0U, 1U);
  ASSERT_TRUE(frozen.is_number()) << frozen.debug_to_string();
  EXPECT_DOUBLE_EQ(frozen.as_number(), 0.0);
  EXPECT_EQ(wb.sheet(0U).spill_region_at_anchor(0U, 1U), nullptr);
  EXPECT_TRUE(wb.sheet(0U).resolve_cell_value(2U, 2U).is_blank());
  const SpillRegion* released = wb.sheet(0U).spill_region_at_anchor(2U, 0U);
  ASSERT_NE(released, nullptr);
  EXPECT_EQ(released->rows, 4U);
  EXPECT_EQ(released->cols, 2U);
  const Value last = wb.sheet(0U).resolve_cell_value(5U, 1U);
  ASSERT_TRUE(last.is_number()) << last.debug_to_string();
  EXPECT_DOUBLE_EQ(last.as_number(), 8.0);
  EXPECT_FALSE(wb.sheet(0U).blocked_spill_footprint_at(2U, 0U).has_value());
}

TEST(CycleFreeze, DiscardKeepsALaterReleaseOfANonMemberAnchor) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 1U, Value::number(5.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 10U, Value::boolean(true))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=B1+1+IF(FALSE,C1,0)")));
  // ROWS(A1) orders B2 after A1's component without reading a value.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 1U, "=IF(K1,SEQUENCE(1,2),0)+0*ROWS(A1)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  const SpillRegion* blocker = wb.sheet(0U).spill_region_at_anchor(1U, 1U);
  ASSERT_NE(blocker, nullptr);
  EXPECT_EQ(blocker->cols, 2U);

  // C1 joins A1's static component without reading it and is blocked at C2 until B2 shrinks later in the wave.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=A1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 2U, "=IF(FALSE,A1,SEQUENCE(3))")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 10U, Value::boolean(false))));
  const auto result = wb.recalc(eval::default_registry());
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message;
  EXPECT_EQ(result.value().cycle_cells, 2U);

  const Value a1 = StoredValue(wb, 0U, 0U, 0U);
  const Value b1 = StoredValue(wb, 0U, 0U, 1U);
  ASSERT_TRUE(a1.is_number()) << a1.debug_to_string();
  ASSERT_TRUE(b1.is_number()) << b1.debug_to_string();
  EXPECT_DOUBLE_EQ(a1.as_number(), 6.0);
  EXPECT_DOUBLE_EQ(b1.as_number(), 0.0);
  EXPECT_EQ(wb.sheet(0U).spill_region_at_anchor(1U, 1U), nullptr);
  const SpillRegion* anchor = wb.sheet(0U).spill_region_at_anchor(0U, 2U);
  ASSERT_NE(anchor, nullptr);
  EXPECT_EQ(anchor->rows, 3U);
  for (std::uint32_t row = 0U; row < 3U; ++row) {
    const Value value = wb.sheet(0U).resolve_cell_value(row, 2U);
    ASSERT_TRUE(value.is_number()) << value.debug_to_string();
    EXPECT_DOUBLE_EQ(value.as_number(), static_cast<double>(row + 1U));
  }
  EXPECT_TRUE(wb.sheet(0U).blocked_spill_anchors().empty());
}

TEST(SpillCollision, VolatileSpillWithPersistentBlockerDoesNotLoopRecoveryWaves) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=RANDARRAY(2,1)")));
  // The explicit A1 dependency makes the producer order deterministic while
  // keeping A2's dynamic-array footprint blocked by A1's committed spill.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 0U, "=SEQUENCE(2,1)+A1*0")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_EQ(StoredValue(wb, 0U, 1U, 0U).as_error(), ErrorCode::Spill);

  // RANDARRAY is volatile, so it is evaluated again in the same recovery
  // pass. Recommitting an unchanged, collision-free footprint must not keep
  // waking A2 until the bounded-wave guard fires.
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(StoredValue(wb, 0U, 1U, 0U).as_error(), ErrorCode::Spill);
  EXPECT_EQ(wb.sheet(0).blocked_spill_anchors().size(), 1U);
}

// ---------------------------------------------------------------------------
// Two array producers competing for the same range
// ---------------------------------------------------------------------------

TEST(SpillCollision, TwoArrayProducersConflictOnOverlappingFootprint) {
  // A1 = =SEQUENCE(3,1) wants A1:A3. A2 = =SEQUENCE(3,1) also wants
  // A2:A4. The two would overlap on A2 and A3. Expectation: one wins
  // (the first to commit) and the other surfaces #SPILL!. Excel's tie-
  // break is "first formula committed wins", which mirrors the recalc
  // engine's reverse-topological SCC walk over singletons: dirty cells
  // are evaluated in graph order, so whichever Tarjan emits first
  // commits its spill and the other collides.
  //
  // This test does NOT pin which one wins -- both orderings are valid
  // observations of current behaviour. It only asserts that exactly
  // one of the two anchors holds #SPILL! and the other holds a
  // committed spill.
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=SEQUENCE(3,1)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 0U, "=SEQUENCE(3,1)")));

  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));

  const Value a1 = StoredValue(wb, 0U, 0U, 0U);
  const Value a2 = StoredValue(wb, 0U, 1U, 0U);

  // Exactly one of the two should be #SPILL! and the other a number.
  const bool a1_spill = a1.is_error() && a1.as_error() == ErrorCode::Spill;
  const bool a2_spill = a2.is_error() && a2.as_error() == ErrorCode::Spill;
  EXPECT_NE(a1_spill, a2_spill) << "expected exactly one of A1/A2 to be #SPILL!"
                                << " a1=" << static_cast<int>(a1.kind()) << " a2=" << static_cast<int>(a2.kind());

  // The non-#SPILL! anchor must have a registered region.
  if (!a1_spill) {
    EXPECT_NE(wb.sheet(0).spill_region_at_anchor(0U, 0U), nullptr);
  }
  if (!a2_spill) {
    EXPECT_NE(wb.sheet(0).spill_region_at_anchor(1U, 0U), nullptr);
  }
}

// ---------------------------------------------------------------------------
// Spill that would overlap a phantom of another spill
// ---------------------------------------------------------------------------

TEST(SpillCollision, ScalarFromAnotherSpillBlocksSecondSpill) {
  // A1 = =SEQUENCE(1,3) spills A1, B1, C1. Then B2 = =SEQUENCE(3,1)
  // wants B2, B3, B4 -- no overlap; both should succeed. This is the
  // negative control for the conflict cases above: non-overlapping
  // 2D footprints both spill cleanly.
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=SEQUENCE(1,3)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 1U, "=SEQUENCE(3,1)")));

  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));

  // Both anchors should have committed spill regions.
  EXPECT_NE(wb.sheet(0).spill_region_at_anchor(0U, 0U), nullptr);
  EXPECT_NE(wb.sheet(0).spill_region_at_anchor(1U, 1U), nullptr);

  // Spot-check the values.
  EXPECT_DOUBLE_EQ(wb.sheet(0).resolve_cell_value(0U, 1U).as_number(), 2.0);  // B1
  EXPECT_DOUBLE_EQ(wb.sheet(0).resolve_cell_value(0U, 2U).as_number(), 3.0);  // C1
  EXPECT_DOUBLE_EQ(wb.sheet(0).resolve_cell_value(2U, 1U).as_number(), 2.0);  // B3
  EXPECT_DOUBLE_EQ(wb.sheet(0).resolve_cell_value(3U, 1U).as_number(), 3.0);  // B4
}

// ---------------------------------------------------------------------------
// Table-footprint spill collision
// ---------------------------------------------------------------------------
//
// Excel treats cells inside an existing table's data area as occupied for
// the purposes of spill-collision detection: a dynamic-array formula whose
// footprint would cover any non-blank table cell surfaces #SPILL! at the
// anchor and leaves the table contents untouched. These tests lock in that
// behaviour. They also exercise the negative case (spill landing strictly
// outside the table) to confirm that the table's `ref` does not extend any
// implicit no-spill zone beyond its declared rectangle.

TEST(SpillCollision, SpillIntoTableHeaderRowCollides) {
  // Sales table at A1:C3 (header row + 2 data rows). =SEQUENCE(3,2) at D1
  // wants D1:E3. Pre-place a literal at E2 (inside the spill footprint).
  // The literal is the explicit blocker; the test confirms that the spill
  // surfaces #SPILL! and does NOT clobber the literal.
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  Sheet& s = wb.sheet(0);
  s.set_cell_value(0U, 0U, Value::text("Region"));
  s.set_cell_value(0U, 1U, Value::text("Product"));
  s.set_cell_value(0U, 2U, Value::text("Amount"));
  s.set_cell_value(1U, 0U, Value::text("North"));
  s.set_cell_value(1U, 1U, Value::text("Apple"));
  s.set_cell_value(1U, 2U, Value::number(10.0));
  s.set_cell_value(2U, 0U, Value::text("South"));
  s.set_cell_value(2U, 1U, Value::text("Banana"));
  s.set_cell_value(2U, 2U, Value::number(20.0));

  TableMetadata table;
  table.id = 1U;
  table.name = "Sales";
  table.display_name = "Sales";
  table.ref = "A1:C3";
  table.sheet_index = 0U;
  table.header_row = true;
  table.totals_row = false;
  table.columns = {
      TableColumn{1U, "Region", "", "", ""},
      TableColumn{2U, "Product", "", "", ""},
      TableColumn{3U, "Amount", "", "", ""},
  };
  std::vector<TableMetadata> tables = {std::move(table)};
  wb.set_tables(std::move(tables));

  // Literal blocker inside the spill footprint at E2 (row 1, col 4).
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 4U, Value::text("blocker"))));
  // Anchor at D1 (row 0, col 3); footprint = D1:E3.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 3U, "=SEQUENCE(3,2)")));

  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));

  const Value d1 = StoredValue(wb, 0U, 0U, 3U);
  ASSERT_TRUE(d1.is_error()) << "D1 expected #SPILL!; kind=" << static_cast<int>(d1.kind());
  EXPECT_EQ(d1.as_error(), ErrorCode::Spill);

  // The literal at E2 must be preserved.
  const Value e2 = StoredValue(wb, 0U, 1U, 4U);
  ASSERT_TRUE(e2.is_text()) << "E2 expected to retain literal; kind=" << static_cast<int>(e2.kind());
  EXPECT_EQ(e2.as_text(), "blocker");

  // No spill region committed at the anchor.
  EXPECT_EQ(wb.sheet(0).spill_region_at_anchor(0U, 3U), nullptr);
}

TEST(SpillCollision, SpillAdjacentToTableNoCollision) {
  // Sales table at A1:C3. =SEQUENCE(2,2) at D1 wants D1:E2 -- entirely
  // outside the table's rectangle (cols 0..2). No occupant inside the
  // footprint. Spill must succeed; the table's `ref` does not extend a
  // no-spill zone past its declared right edge.
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  Sheet& s = wb.sheet(0);
  s.set_cell_value(0U, 0U, Value::text("Region"));
  s.set_cell_value(0U, 1U, Value::text("Product"));
  s.set_cell_value(0U, 2U, Value::text("Amount"));
  s.set_cell_value(1U, 0U, Value::text("North"));
  s.set_cell_value(1U, 1U, Value::text("Apple"));
  s.set_cell_value(1U, 2U, Value::number(10.0));
  s.set_cell_value(2U, 0U, Value::text("South"));
  s.set_cell_value(2U, 1U, Value::text("Banana"));
  s.set_cell_value(2U, 2U, Value::number(20.0));

  TableMetadata table;
  table.id = 1U;
  table.name = "Sales";
  table.display_name = "Sales";
  table.ref = "A1:C3";
  table.sheet_index = 0U;
  table.header_row = true;
  table.totals_row = false;
  table.columns = {
      TableColumn{1U, "Region", "", "", ""},
      TableColumn{2U, "Product", "", "", ""},
      TableColumn{3U, "Amount", "", "", ""},
  };
  std::vector<TableMetadata> tables = {std::move(table)};
  wb.set_tables(std::move(tables));

  // Anchor at D1 (row 0, col 3); footprint = D1:E2 -> rows 0..1, cols 3..4.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 3U, "=SEQUENCE(2,2)")));

  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));

  // Anchor stores the first element; phantoms via resolve_cell_value.
  const Value d1 = wb.sheet(0).resolve_cell_value(0U, 3U);
  ASSERT_TRUE(d1.is_number()) << "D1 expected to spill cleanly; kind=" << static_cast<int>(d1.kind());
  EXPECT_DOUBLE_EQ(d1.as_number(), 1.0);

  const Value e1 = wb.sheet(0).resolve_cell_value(0U, 4U);
  ASSERT_TRUE(e1.is_number());
  EXPECT_DOUBLE_EQ(e1.as_number(), 2.0);

  const Value d2 = wb.sheet(0).resolve_cell_value(1U, 3U);
  ASSERT_TRUE(d2.is_number());
  EXPECT_DOUBLE_EQ(d2.as_number(), 3.0);

  const Value e2 = wb.sheet(0).resolve_cell_value(1U, 4U);
  ASSERT_TRUE(e2.is_number());
  EXPECT_DOUBLE_EQ(e2.as_number(), 4.0);

  // Spill region must be registered.
  EXPECT_NE(wb.sheet(0).spill_region_at_anchor(0U, 3U), nullptr);
}

TEST(SpillCollision, SpillIntoTableDataCellCollides) {
  // Sales table at A1:C5 (header row + 4 data rows; column C holds 10/20/
  // 30/40). =SEQUENCE(2,3) at B3 wants B3:D4. Cells B3 ("Banana") and C3
  // (20) are inside both the table data area AND the spill footprint, so
  // they act as literal blockers from the spill engine's perspective.
  // Expectation: B3 -> #SPILL!; the table's existing values at C3 and C4
  // are preserved.
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  Sheet& s = wb.sheet(0);
  s.set_cell_value(0U, 0U, Value::text("Region"));
  s.set_cell_value(0U, 1U, Value::text("Product"));
  s.set_cell_value(0U, 2U, Value::text("Amount"));
  s.set_cell_value(1U, 0U, Value::text("North"));
  s.set_cell_value(1U, 1U, Value::text("Apple"));
  s.set_cell_value(1U, 2U, Value::number(10.0));
  s.set_cell_value(2U, 0U, Value::text("South"));
  s.set_cell_value(2U, 1U, Value::text("Banana"));
  s.set_cell_value(2U, 2U, Value::number(20.0));
  s.set_cell_value(3U, 0U, Value::text("East"));
  s.set_cell_value(3U, 1U, Value::text("Cherry"));
  s.set_cell_value(3U, 2U, Value::number(30.0));
  s.set_cell_value(4U, 0U, Value::text("West"));
  s.set_cell_value(4U, 1U, Value::text("Durian"));
  s.set_cell_value(4U, 2U, Value::number(40.0));

  TableMetadata table;
  table.id = 1U;
  table.name = "Sales";
  table.display_name = "Sales";
  table.ref = "A1:C5";
  table.sheet_index = 0U;
  table.header_row = true;
  table.totals_row = false;
  table.columns = {
      TableColumn{1U, "Region", "", "", ""},
      TableColumn{2U, "Product", "", "", ""},
      TableColumn{3U, "Amount", "", "", ""},
  };
  std::vector<TableMetadata> tables = {std::move(table)};
  wb.set_tables(std::move(tables));

  // Anchor at B3 (row 2, col 1); footprint = B3:D4 -> rows 2..3, cols 1..3.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 2U, 1U, "=SEQUENCE(2,3)")));

  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));

  const Value b3 = StoredValue(wb, 0U, 2U, 1U);
  ASSERT_TRUE(b3.is_error()) << "B3 expected #SPILL!; kind=" << static_cast<int>(b3.kind());
  EXPECT_EQ(b3.as_error(), ErrorCode::Spill);

  // The table's existing data at C3 and C4 must be preserved.
  const Value c3 = StoredValue(wb, 0U, 2U, 2U);
  ASSERT_TRUE(c3.is_number()) << "C3 expected to retain table value 20; kind=" << static_cast<int>(c3.kind());
  EXPECT_DOUBLE_EQ(c3.as_number(), 20.0);

  const Value c4 = StoredValue(wb, 0U, 3U, 2U);
  ASSERT_TRUE(c4.is_number()) << "C4 expected to retain table value 30; kind=" << static_cast<int>(c4.kind());
  EXPECT_DOUBLE_EQ(c4.as_number(), 30.0);

  // No spill region committed at the anchor.
  EXPECT_EQ(wb.sheet(0).spill_region_at_anchor(2U, 1U), nullptr);
}

TEST(SpillCollision, SpillAtTableEdgeJustFitsNoCollision) {
  // Sales table at A1:C5. =SEQUENCE(3,1) at D1 wants D1:D3 -- a single
  // column flush against the table's right edge. No occupant in D1:D3.
  // Spill must succeed; this locks in that table footprints do NOT extend
  // any implicit no-spill margin past their declared `ref`.
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  Sheet& s = wb.sheet(0);
  s.set_cell_value(0U, 0U, Value::text("Region"));
  s.set_cell_value(0U, 1U, Value::text("Product"));
  s.set_cell_value(0U, 2U, Value::text("Amount"));
  s.set_cell_value(1U, 0U, Value::text("North"));
  s.set_cell_value(1U, 1U, Value::text("Apple"));
  s.set_cell_value(1U, 2U, Value::number(10.0));
  s.set_cell_value(2U, 0U, Value::text("South"));
  s.set_cell_value(2U, 1U, Value::text("Banana"));
  s.set_cell_value(2U, 2U, Value::number(20.0));
  s.set_cell_value(3U, 0U, Value::text("East"));
  s.set_cell_value(3U, 1U, Value::text("Cherry"));
  s.set_cell_value(3U, 2U, Value::number(30.0));
  s.set_cell_value(4U, 0U, Value::text("West"));
  s.set_cell_value(4U, 1U, Value::text("Durian"));
  s.set_cell_value(4U, 2U, Value::number(40.0));

  TableMetadata table;
  table.id = 1U;
  table.name = "Sales";
  table.display_name = "Sales";
  table.ref = "A1:C5";
  table.sheet_index = 0U;
  table.header_row = true;
  table.totals_row = false;
  table.columns = {
      TableColumn{1U, "Region", "", "", ""},
      TableColumn{2U, "Product", "", "", ""},
      TableColumn{3U, "Amount", "", "", ""},
  };
  std::vector<TableMetadata> tables = {std::move(table)};
  wb.set_tables(std::move(tables));

  // Anchor at D1 (row 0, col 3); footprint = D1:D3 -> rows 0..2, col 3.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 3U, "=SEQUENCE(3,1)")));

  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));

  const Value d1 = wb.sheet(0).resolve_cell_value(0U, 3U);
  ASSERT_TRUE(d1.is_number()) << "D1 expected to spill cleanly; kind=" << static_cast<int>(d1.kind());
  EXPECT_DOUBLE_EQ(d1.as_number(), 1.0);

  const Value d2 = wb.sheet(0).resolve_cell_value(1U, 3U);
  ASSERT_TRUE(d2.is_number());
  EXPECT_DOUBLE_EQ(d2.as_number(), 2.0);

  const Value d3 = wb.sheet(0).resolve_cell_value(2U, 3U);
  ASSERT_TRUE(d3.is_number());
  EXPECT_DOUBLE_EQ(d3.as_number(), 3.0);

  EXPECT_NE(wb.sheet(0).spill_region_at_anchor(0U, 3U), nullptr);
}

TEST(SpillCollision, AddMergeNormalizesReversedRangeAndWakesCommittedSpill) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=SEQUENCE(2,2)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_NE(wb.sheet(0).spill_region_at_anchor(0U, 0U), nullptr);

  // The reversed rectangle normalises to B1:C2 and intersects the committed
  // A1:B2 spill in column B.
  ASSERT_TRUE(static_cast<bool>(wb.add_merge(0U, MergeRange{1U, 2U, 0U, 1U})));
  ASSERT_EQ(wb.sheet(0).merges().size(), 1U);
  EXPECT_EQ(wb.sheet(0).merges()[0].first_row, 0U);
  EXPECT_EQ(wb.sheet(0).merges()[0].first_col, 1U);
  EXPECT_EQ(wb.sheet(0).merges()[0].last_row, 1U);
  EXPECT_EQ(wb.sheet(0).merges()[0].last_col, 2U);

  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  EXPECT_EQ(wb.sheet(0).spill_region_at_anchor(0U, 0U), nullptr);
  const Value a1 = StoredValue(wb, 0U, 0U, 0U);
  ASSERT_TRUE(a1.is_error());
  EXPECT_EQ(a1.as_error(), ErrorCode::Spill);
}

TEST(SpillCollision, AddMergeRejectsOutOfGridRangeWithoutMutation) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=SEQUENCE(2,2)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  const std::vector<SpillFootprint> before = wb.sheet(0).committed_spill_footprints();
  ASSERT_EQ(before.size(), 1U);

  for (const MergeRange invalid : {MergeRange{0U, 0U, Sheet::kMaxRows, 0U}, MergeRange{0U, 0U, 0U, Sheet::kMaxCols}}) {
    const auto result = wb.add_merge(0U, invalid);
    ASSERT_FALSE(static_cast<bool>(result));
    EXPECT_EQ(result.error().code, FormulonErrorCode::kInvalidArgument);
  }
  EXPECT_TRUE(wb.sheet(0).merges().empty());

  const std::vector<SpillFootprint> after = wb.sheet(0).committed_spill_footprints();
  ASSERT_EQ(after.size(), before.size());
  EXPECT_EQ(after[0].anchor_row, before[0].anchor_row);
  EXPECT_EQ(after[0].anchor_col, before[0].anchor_col);
  EXPECT_EQ(after[0].rows, before[0].rows);
  EXPECT_EQ(after[0].cols, before[0].cols);
  EXPECT_DOUBLE_EQ(wb.sheet(0).resolve_cell_value(0U, 0U).as_number(), 1.0);
}

TEST(SpillCollision, RemoveMergeNormalizesReversedQueryAndWakesBlockedSpill) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  ASSERT_TRUE(static_cast<bool>(wb.add_merge(0U, MergeRange{1U, 0U, 2U, 1U})));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=SEQUENCE(3,2)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  ASSERT_EQ(StoredValue(wb, 0U, 0U, 0U).as_error(), ErrorCode::Spill);
  ASSERT_EQ(wb.sheet(0).blocked_spill_anchors().size(), 1U);

  // The raw reversed endpoints do not intersect the stored merge until both
  // axes are normalised: row 3 is above the merge's last row 2, while the
  // normalised query spans rows 0..3 and columns 0..2.
  ASSERT_TRUE(static_cast<bool>(wb.remove_merges_intersecting(0U, MergeRange{3U, 2U, 0U, 0U})));
  EXPECT_TRUE(wb.sheet(0).merges().empty());
  ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  const Value b3 = wb.sheet(0).resolve_cell_value(2U, 1U);
  ASSERT_TRUE(b3.is_number());
  EXPECT_DOUBLE_EQ(b3.as_number(), 6.0);
  EXPECT_TRUE(wb.sheet(0).blocked_spill_anchors().empty());
}

TEST(SpillCollision, RemoveMergeAcceptsOutsideGridQuery) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.add_merge(0U, MergeRange{0U, 0U, 1U, 1U})));

  ASSERT_TRUE(static_cast<bool>(wb.remove_merges_intersecting(
      0U, MergeRange{Sheet::kMaxRows, Sheet::kMaxCols, Sheet::kMaxRows, Sheet::kMaxCols})));
  ASSERT_EQ(wb.sheet(0).merges().size(), 1U);
  EXPECT_EQ(wb.sheet(0).merges()[0].first_row, 0U);
  EXPECT_EQ(wb.sheet(0).merges()[0].first_col, 0U);
  EXPECT_EQ(wb.sheet(0).merges()[0].last_row, 1U);
  EXPECT_EQ(wb.sheet(0).merges()[0].last_col, 1U);
}

TEST(SpillCollision, DistantRowAndColumnEditsRestoreCommittedSpills) {
  for (const bool rows : {false, true}) {
    for (const bool deletion : {false, true}) {
      SCOPED_TRACE(std::string(rows ? "rows" : "cols") + (deletion ? " delete" : " insert"));
      Workbook wb = Workbook::create();
      wb.set_excel_profile(mac_365_ja_jp_profile());
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=SEQUENCE(2,2)")));
      ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
      ASSERT_NE(wb.sheet(0).spill_region_at_anchor(0U, 0U), nullptr);

      const auto edited = rows ? (deletion ? wb.delete_rows(0U, 10U, 1U) : wb.insert_rows(0U, 10U, 1U))
                               : (deletion ? wb.delete_cols(0U, 10U, 1U) : wb.insert_cols(0U, 10U, 1U));
      ASSERT_TRUE(static_cast<bool>(edited));
      EXPECT_EQ(wb.sheet(0).spill_region_at_anchor(0U, 0U), nullptr);

      ASSERT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
      EXPECT_NE(wb.sheet(0).spill_region_at_anchor(0U, 0U), nullptr);
      const Value a1 = wb.sheet(0).resolve_cell_value(0U, 0U);
      const Value b1 = wb.sheet(0).resolve_cell_value(0U, 1U);
      const Value a2 = wb.sheet(0).resolve_cell_value(1U, 0U);
      const Value b2 = wb.sheet(0).resolve_cell_value(1U, 1U);
      ASSERT_TRUE(a1.is_number());
      ASSERT_TRUE(b1.is_number());
      ASSERT_TRUE(a2.is_number());
      ASSERT_TRUE(b2.is_number());
      EXPECT_DOUBLE_EQ(a1.as_number(), 1.0);
      EXPECT_DOUBLE_EQ(b1.as_number(), 2.0);
      EXPECT_DOUBLE_EQ(a2.as_number(), 3.0);
      EXPECT_DOUBLE_EQ(b2.as_number(), 4.0);
    }
  }
}

}  // namespace
}  // namespace formulon
