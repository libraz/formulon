//
// Unit tests for the bare whole-axis reference as a spilling expression
// (`=A:A`, `=A:C`, `=1:2`, `=3:3` standing as the entire formula).
//
// Excel 365 gives such a reference the array of the *declared* rectangle —
// rows 1..1048576 for a column span, columns A..XFD for a row span — and
// spills it from the formula cell. Nothing is trimmed to the populated
// extent, which is what makes three consequences observable and is what
// these tests pin:
//
//   * geometry: the rectangle must fit measured from the formula cell, so a
//     whole-column reference only spills from row 1 and a whole-row
//     reference only from column A; anywhere else is `#SPILL!`;
//   * footprint: an occupied cell anywhere inside the declared rectangle
//     blocks the spill, including far outside the populated extent of the
//     source;
//   * self-reference: a formula inside the axis it references is circular.
//     The cycle keeps prior values, or 0 when no value was computed.
//
// The recalc path is used rather than ad-hoc evaluation because only a
// committed spill exposes the footprint and the phantom cells.
//
// Observed Excel behaviour: tests/oracle/cases/whole_axis_spill.yaml.

#include <cstdint>
#include <string>
#include <vector>

#include "eval/adhoc_eval.h"
#include "eval/eval_context.h"
#include "eval/eval_state.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "eval/tree_walker.h"
#include "gtest/gtest.h"
#include "parser/parser.h"
#include "sheet.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

// Seeds `wb`'s first sheet with `formula` at (`row`, `col`) and recalcs.
// Returns the sheet so callers can read the anchor and the spilled cells.
// `formula` is a `const char*` so the call creates no temporary: the returned
// reference points into `wb`, but any temporary argument makes GCC read the
// result as possibly dangling (-Wdangling-reference).
Sheet& RecalcWith(Workbook& wb, std::uint32_t row, std::uint32_t col, const char* formula) {
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row, col, formula)));
  EXPECT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  return wb.sheet(0);
}

void SeedNumber(Workbook& wb, std::uint32_t row, std::uint32_t col, double value) {
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, row, col, Value::number(value))));
}

// Evaluates the formula already stored at (`row`, `col`) through the
// read-only driver, which is the shape every C ABI ad-hoc caller uses. It differs from recalc in one way that matters
// here: the dependency graph is not consulted, so a cycle has to be recognised by the evaluator itself rather than by
// the engine's SCC pass. Assertions that only drive recalc cannot see the difference.
Value AdhocValue(const Workbook& wb, const Sheet& sheet, std::uint32_t row, std::uint32_t col,
                 const std::string& formula) {
  Arena arena;
  return evaluate_formula_text_array(wb, sheet, row, col, formula, arena, default_registry());
}

// Same driver, but also reports what the evaluation allocated. Every cell a
// whole-axis result materialises passes through this arena, so the byte
// count is a direct, non-timing-based witness of whether the rectangle was
// built. A refused footprint must decide without building it.
Value AdhocValueAndBytes(const Workbook& wb, const Sheet& sheet, std::uint32_t row, std::uint32_t col,
                         const std::string& formula, std::size_t* out_bytes) {
  Arena arena;
  const Value v = evaluate_formula_text_array(wb, sheet, row, col, formula, arena, default_registry());
  *out_bytes = arena.bytes_used();
  return v;
}

// One full grid column of `Value`s. A materialised whole-column rectangle
// cannot come in under this; a refusal that skips materialising stays orders
// of magnitude below it.
constexpr std::size_t kWholeColumnBytes = static_cast<std::size_t>(Sheet::kMaxRows) * sizeof(Value);

// ---------------------------------------------------------------------------
// Geometry: the declared rectangle has to fit from the formula cell.
// ---------------------------------------------------------------------------

TEST(WholeAxisSpill, WholeColumnBelowRowOneOverflows) {
  // `=A:A` at Z2: the 1048576-row rectangle no longer fits below row 2.
  Workbook wb = Workbook::create();
  SeedNumber(wb, 0U, 0U, 1.0);
  SeedNumber(wb, 1U, 0U, 2.0);
  SeedNumber(wb, 2U, 0U, 3.0);
  const Sheet& sheet = RecalcWith(wb, 1U, 25U, "=A:A");
  const Value v = sheet.resolve_cell_value(1U, 25U);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Spill);
  EXPECT_EQ(sheet.spill_region_at_anchor(1U, 25U), nullptr);
}

TEST(WholeAxisSpill, MultiColumnSpanBelowRowOneOverflows) {
  // `=A:C` at Z2: the same overflow with a three-column span.
  Workbook wb = Workbook::create();
  SeedNumber(wb, 0U, 0U, 1.0);
  SeedNumber(wb, 1U, 0U, 2.0);
  SeedNumber(wb, 0U, 1U, 10.0);
  SeedNumber(wb, 0U, 2U, 100.0);
  const Sheet& sheet = RecalcWith(wb, 1U, 25U, "=A:C");
  const Value v = sheet.resolve_cell_value(1U, 25U);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Spill);
}

TEST(WholeAxisSpill, WholeRowRightOfColumnAOverflows) {
  // `=1:2` at B5: the 16384-column rectangle no longer fits right of B.
  Workbook wb = Workbook::create();
  SeedNumber(wb, 0U, 0U, 1.0);
  SeedNumber(wb, 1U, 0U, 2.0);
  SeedNumber(wb, 0U, 1U, 10.0);
  SeedNumber(wb, 0U, 2U, 100.0);
  const Sheet& sheet = RecalcWith(wb, 4U, 1U, "=1:2");
  const Value v = sheet.resolve_cell_value(4U, 1U);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Spill);
}

// ---------------------------------------------------------------------------
// Footprint: a blocker anywhere in the declared rectangle stops the spill,
// including far outside the populated extent of the source.
// ---------------------------------------------------------------------------

TEST(WholeAxisSpill, BlockerFarBelowPopulatedExtentStopsColumnSpill) {
  // `=A:A` at Z1 with Z500 occupied. Column A holds three cells, so a
  // used-range footprint would clear row 500 and let the spill through;
  // the declared rectangle reaches it and Excel reports `#SPILL!`.
  Workbook wb = Workbook::create();
  SeedNumber(wb, 0U, 0U, 1.0);
  SeedNumber(wb, 1U, 0U, 2.0);
  SeedNumber(wb, 2U, 0U, 3.0);
  SeedNumber(wb, 499U, 25U, 7.0);
  const Sheet& sheet = RecalcWith(wb, 0U, 25U, "=A:A");
  const Value v = sheet.resolve_cell_value(0U, 25U);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Spill);
  EXPECT_EQ(sheet.spill_region_at_anchor(0U, 25U), nullptr);
  // The blocker keeps its own value; a refused spill writes nothing.
  EXPECT_EQ(sheet.resolve_cell_value(499U, 25U).as_number(), 7.0);
}

TEST(WholeAxisSpill, BlockerRightOfPopulatedExtentStopsRowSpill) {
  // `=3:3` at A5 with Z5 occupied. Row 3 holds two cells; column Z lies
  // inside the full-width footprint.
  Workbook wb = Workbook::create();
  SeedNumber(wb, 2U, 0U, 3.0);
  SeedNumber(wb, 2U, 1U, 30.0);
  SeedNumber(wb, 4U, 25U, 9.0);
  const Sheet& sheet = RecalcWith(wb, 4U, 0U, "=3:3");
  const Value v = sheet.resolve_cell_value(4U, 0U);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Spill);
  EXPECT_EQ(sheet.resolve_cell_value(4U, 25U).as_number(), 9.0);
}

// ---------------------------------------------------------------------------
// Self-reference: the formula cell lies inside the referenced axis. Both
// cases are laid out so the rectangle fits and the runway is clear, leaving
// circularity as the only thing that can stop the spill.
// ---------------------------------------------------------------------------

TEST(WholeAxisSpill, ColumnContainingItsOwnFormulaCellIsCircular) {
  // `=A:A` at A1, column A otherwise empty. The formula cell is the cycle's
  // only member, and Excel leaves it at 0 with iterative calculation off.
  //
  // Both drivers are asserted: recalc judges the cycle from recorded reads,
  // while the read-only driver has no engine and recognises it itself.
  Workbook wb = Workbook::create();
  SeedNumber(wb, 0U, 1U, 10.0);
  SeedNumber(wb, 0U, 2U, 100.0);
  const Sheet& sheet = RecalcWith(wb, 0U, 0U, "=A:A");
  const Value v = sheet.resolve_cell_value(0U, 0U);
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 0.0);
  EXPECT_EQ(sheet.spill_region_at_anchor(0U, 0U), nullptr);

  const Value adhoc = AdhocValue(wb, sheet, 0U, 0U, "=A:A");
  ASSERT_TRUE(adhoc.is_number()) << adhoc.debug_to_string();
  EXPECT_EQ(adhoc.as_number(), 0.0);
}

TEST(WholeAxisSpill, RowContainingItsOwnFormulaCellIsCircular) {
  // `=5:5` at A5, row 5 otherwise empty. Same two drivers, same reason.
  Workbook wb = Workbook::create();
  SeedNumber(wb, 0U, 0U, 1.0);
  SeedNumber(wb, 0U, 1U, 10.0);
  const Sheet& sheet = RecalcWith(wb, 4U, 0U, "=5:5");
  const Value v = sheet.resolve_cell_value(4U, 0U);
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 0.0);

  const Value adhoc = AdhocValue(wb, sheet, 4U, 0U, "=5:5");
  ASSERT_TRUE(adhoc.is_number()) << adhoc.debug_to_string();
  EXPECT_EQ(adhoc.as_number(), 0.0);
}

TEST(WholeAxisSpill, CircularityIsDecidedBeforeTheFootprint) {
  // `=A:A` at A1 with A2 and A3 occupied is circular *and* blocked at once.
  // Circularity wins: the formula reads its own result, so it never spills
  // and the footprint is never consulted. The two clear-runway cases above
  // cannot show this — they remove the blocker precisely so that only the
  // cycle can fire, which makes them blind to the ordering.
  Workbook wb = Workbook::create();
  SeedNumber(wb, 1U, 0U, 2.0);
  SeedNumber(wb, 2U, 0U, 3.0);
  const Sheet& sheet = RecalcWith(wb, 0U, 0U, "=A:A");
  const Value v = sheet.resolve_cell_value(0U, 0U);
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 0.0);
}

TEST(WholeAxisSpill, AnotherFormulaInsideTheAxisKeepsTheCyclePolicy) {
  // A2 reads A1, so `=A:A` at A1 closes a cycle through two cells, whose
  // members have no prior values.
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 0U, "=A1+1")));
  const Sheet& sheet = RecalcWith(wb, 0U, 0U, "=A:A");
  const Value v = sheet.resolve_cell_value(0U, 0U);
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 0.0);
  const Value inside = sheet.resolve_cell_value(1U, 0U);
  ASSERT_TRUE(inside.is_number()) << inside.debug_to_string();
  EXPECT_EQ(inside.as_number(), 0.0);
  EXPECT_EQ(wb.recalc_engine().unresolved_cycle_cells(0U),
            (std::vector<CellNodeId>{CellNodeId{0U, 0U, 0U}, CellNodeId{0U, 1U, 0U}}));
}

TEST(WholeAxisSpill, SelfReferenceKeepsItsPriorValue) {
  // A loaded book carries values for the cycle; A5 dirties A:A without breaking it.
  Workbook wb = Workbook::create();
  const Sheet& sole = RecalcWith(wb, 0U, 0U, "=A:A");
  ASSERT_EQ(wb.recalc_engine().unresolved_cycle_cells(0U), (std::vector<CellNodeId>{CellNodeId{0U, 0U, 0U}}));
  wb.sheet(0U).set_cell_cached_value(0U, 0U, Value::number(9.0));
  SeedNumber(wb, 4U, 0U, 4.0);
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  const Value alone = sole.resolve_cell_value(0U, 0U);
  ASSERT_TRUE(alone.is_number()) << alone.debug_to_string();
  EXPECT_EQ(alone.as_number(), 9.0);
  EXPECT_EQ(wb.recalc_engine().unresolved_cycle_cells(0U), (std::vector<CellNodeId>{CellNodeId{0U, 0U, 0U}}));

  const Sheet& pair = RecalcWith(wb, 1U, 0U, "=A1+1");
  ASSERT_EQ(wb.recalc_engine().unresolved_cycle_cells(0U),
            (std::vector<CellNodeId>{CellNodeId{0U, 0U, 0U}, CellNodeId{0U, 1U, 0U}}));
  wb.sheet(0U).set_cell_cached_value(1U, 0U, Value::number(10.0));
  SeedNumber(wb, 4U, 0U, 5.0);
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  const Value anchor = pair.resolve_cell_value(0U, 0U);
  const Value inside = pair.resolve_cell_value(1U, 0U);
  ASSERT_TRUE(anchor.is_number()) << anchor.debug_to_string();
  ASSERT_TRUE(inside.is_number()) << inside.debug_to_string();
  EXPECT_EQ(anchor.as_number(), 9.0);
  EXPECT_EQ(inside.as_number(), 10.0);
}

TEST(WholeAxisSpill, UnrelatedFormulaInsideTheAxisLeavesTheCellItsOwnCycle) {
  // A5 `=1+1` sits inside A:A but does not read A1, so `=A:A` at A1 is still
  // the only member of its cycle: 0 in both drivers, as with A5 absent.
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 4U, 0U, "=1+1")));
  const Sheet& sheet = RecalcWith(wb, 0U, 0U, "=A:A");
  const Value v = sheet.resolve_cell_value(0U, 0U);
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), 0.0);

  const Value adhoc = AdhocValue(wb, sheet, 0U, 0U, "=A:A");
  ASSERT_TRUE(adhoc.is_number()) << adhoc.debug_to_string();
  EXPECT_EQ(adhoc.as_number(), 0.0);
}

TEST(WholeAxisSpill, DerivedSelfReferenceIsZero) {
  // `=A:A+0` at A1, `=SUM(C:C*1)` at C1 and `=E1+1` at E1 read their own
  // cell through an operation rather than as a bare range; the cell is still
  // the cycle's only member. The read-only driver reads the cell as 0 and
  // evaluates the whole-axis formulas around it, so their top-left element
  // is the same 0.
  Workbook wb = Workbook::create();
  const struct {
    std::uint32_t col;
    const char* formula;
    bool read_only_zero;
  } cases[] = {{0U, "=A:A+0", true}, {2U, "=SUM(C:C*1)", true}, {4U, "=E1+1", false}};
  for (const auto& c : cases) {
    const Sheet& sheet = RecalcWith(wb, 0U, c.col, c.formula);
    const Value v = sheet.resolve_cell_value(0U, c.col);
    ASSERT_TRUE(v.is_number()) << c.formula << " " << v.debug_to_string();
    EXPECT_EQ(v.as_number(), 0.0) << c.formula;
    EXPECT_EQ(sheet.spill_region_at_anchor(0U, c.col), nullptr) << c.formula;
    if (c.read_only_zero) {
      // The arena must outlive the element read below.
      Arena arena;
      Value adhoc = evaluate_formula_text_array(wb, sheet, 0U, c.col, c.formula, arena, default_registry());
      if (adhoc.is_array()) {
        adhoc = adhoc.as_array_cells()[0];
      }
      ASSERT_TRUE(adhoc.is_number()) << c.formula << " " << adhoc.debug_to_string();
      EXPECT_EQ(adhoc.as_number(), 0.0) << c.formula;
    }
  }
}

TEST(WholeAxisSpill, RowsOfASelfReferenceReadsOnlyTheShape) {
  // `=ROWS(G:G+0)` in G1 sizes the operation from G:G's declared rectangle
  // without reading any cell, so it is not circular in either driver.
  Workbook wb = Workbook::create();
  const Sheet& sheet = RecalcWith(wb, 0U, 6U, "=ROWS(G:G+0)");
  const Value v = sheet.resolve_cell_value(0U, 6U);
  ASSERT_TRUE(v.is_number()) << v.debug_to_string();
  EXPECT_EQ(v.as_number(), static_cast<double>(Sheet::kMaxRows));
  const Value adhoc = AdhocValue(wb, sheet, 0U, 6U, "=ROWS(G:G+0)");
  ASSERT_TRUE(adhoc.is_number()) << adhoc.debug_to_string();
  EXPECT_EQ(adhoc.as_number(), static_cast<double>(Sheet::kMaxRows));
}

TEST(WholeAxisSpill, BlockedButNotCircularStillReportsSpill) {
  // The control for the case above, identical except that the referenced
  // axis does not contain the formula cell. Blocked and not circular, so
  // the footprint decides and the answer is `#SPILL!`. The pair is what
  // localises an inverted ordering: this one passes either way, the one
  // above only passes when circularity is settled first.
  Workbook wb = Workbook::create();
  SeedNumber(wb, 1U, 0U, 2.0);
  SeedNumber(wb, 2U, 0U, 3.0);
  const Sheet& sheet = RecalcWith(wb, 0U, 0U, "=B:B");
  const Value v = sheet.resolve_cell_value(0U, 0U);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Spill);
}

// ---------------------------------------------------------------------------
// The full-rectangle spills. The oracle harness cannot capture a 16384-cell
// spill, so its goldens carry the shape plus the cells Excel was sampled at;
// these tests assert exactly those samples.
// ---------------------------------------------------------------------------

TEST(WholeAxisSpill, SingleRowSpillsFullGridWidth) {
  // `=3:3` at A5 spills 1x16384: A5=3, B5=30 from row 3, C5 and XFD5 both
  // 0 for the unpopulated cells, A6 outside the footprint and so blank.
  Workbook wb = Workbook::create();
  SeedNumber(wb, 2U, 0U, 3.0);
  SeedNumber(wb, 2U, 1U, 30.0);
  const Sheet& sheet = RecalcWith(wb, 4U, 0U, "=3:3");
  const SpillRegion* region = sheet.spill_region_at_anchor(4U, 0U);
  ASSERT_NE(region, nullptr);
  EXPECT_EQ(region->rows, 1U);
  EXPECT_EQ(region->cols, Sheet::kMaxCols);
  EXPECT_EQ(sheet.resolve_cell_value(4U, 0U).as_number(), 3.0);
  EXPECT_EQ(sheet.resolve_cell_value(4U, 1U).as_number(), 30.0);
  EXPECT_EQ(sheet.resolve_cell_value(4U, 2U).as_number(), 0.0);
  EXPECT_EQ(sheet.resolve_cell_value(4U, Sheet::kMaxCols - 1U).as_number(), 0.0);
  EXPECT_TRUE(sheet.resolve_cell_value(5U, 0U).is_blank());
}

TEST(WholeAxisSpill, RowPairSpillsFullGridWidth) {
  // `=1:2` at A5 spills 2x16384 across both referenced rows.
  Workbook wb = Workbook::create();
  SeedNumber(wb, 0U, 0U, 1.0);
  SeedNumber(wb, 1U, 0U, 2.0);
  SeedNumber(wb, 0U, 1U, 10.0);
  SeedNumber(wb, 0U, 2U, 100.0);
  const Sheet& sheet = RecalcWith(wb, 4U, 0U, "=1:2");
  const SpillRegion* region = sheet.spill_region_at_anchor(4U, 0U);
  ASSERT_NE(region, nullptr);
  EXPECT_EQ(region->rows, 2U);
  EXPECT_EQ(region->cols, Sheet::kMaxCols);
  EXPECT_EQ(sheet.resolve_cell_value(4U, 0U).as_number(), 1.0);
  EXPECT_EQ(sheet.resolve_cell_value(4U, 1U).as_number(), 10.0);
  EXPECT_EQ(sheet.resolve_cell_value(4U, 2U).as_number(), 100.0);
  EXPECT_EQ(sheet.resolve_cell_value(5U, 0U).as_number(), 2.0);
  EXPECT_EQ(sheet.resolve_cell_value(5U, 1U).as_number(), 0.0);
  EXPECT_EQ(sheet.resolve_cell_value(4U, Sheet::kMaxCols - 1U).as_number(), 0.0);
  EXPECT_EQ(sheet.resolve_cell_value(5U, Sheet::kMaxCols - 1U).as_number(), 0.0);
}

TEST(WholeAxisSpill, SingleColumnSpillsFullGridHeight) {
  // `=A:A` at Z1 spills 1048576x1: the source cells, then 0 all the way to
  // the last row. AA1 sits outside the one-column footprint.
  Workbook wb = Workbook::create();
  SeedNumber(wb, 0U, 0U, 1.0);
  SeedNumber(wb, 1U, 0U, 2.0);
  SeedNumber(wb, 2U, 0U, 3.0);
  const Sheet& sheet = RecalcWith(wb, 0U, 25U, "=A:A");
  const SpillRegion* region = sheet.spill_region_at_anchor(0U, 25U);
  ASSERT_NE(region, nullptr);
  EXPECT_EQ(region->rows, Sheet::kMaxRows);
  EXPECT_EQ(region->cols, 1U);
  EXPECT_EQ(sheet.resolve_cell_value(0U, 25U).as_number(), 1.0);
  EXPECT_EQ(sheet.resolve_cell_value(1U, 25U).as_number(), 2.0);
  EXPECT_EQ(sheet.resolve_cell_value(2U, 25U).as_number(), 3.0);
  EXPECT_EQ(sheet.resolve_cell_value(3U, 25U).as_number(), 0.0);
  EXPECT_EQ(sheet.resolve_cell_value(Sheet::kMaxRows - 1U, 25U).as_number(), 0.0);
  EXPECT_TRUE(sheet.resolve_cell_value(0U, 26U).is_blank());
}

TEST(WholeAxisSpill, MultiColumnSpanSpillsFullGridHeight) {
  // `=A:C` at Z1 spills 1048576x3, carrying the column offsets across.
  Workbook wb = Workbook::create();
  SeedNumber(wb, 0U, 0U, 1.0);
  SeedNumber(wb, 1U, 0U, 2.0);
  SeedNumber(wb, 0U, 1U, 10.0);
  SeedNumber(wb, 0U, 2U, 100.0);
  const Sheet& sheet = RecalcWith(wb, 0U, 25U, "=A:C");
  const SpillRegion* region = sheet.spill_region_at_anchor(0U, 25U);
  ASSERT_NE(region, nullptr);
  EXPECT_EQ(region->rows, Sheet::kMaxRows);
  EXPECT_EQ(region->cols, 3U);
  EXPECT_EQ(sheet.resolve_cell_value(0U, 25U).as_number(), 1.0);
  EXPECT_EQ(sheet.resolve_cell_value(0U, 26U).as_number(), 10.0);
  EXPECT_EQ(sheet.resolve_cell_value(0U, 27U).as_number(), 100.0);
  EXPECT_EQ(sheet.resolve_cell_value(1U, 25U).as_number(), 2.0);
  EXPECT_EQ(sheet.resolve_cell_value(1U, 26U).as_number(), 0.0);
  EXPECT_EQ(sheet.resolve_cell_value(2U, 27U).as_number(), 0.0);
  EXPECT_TRUE(sheet.resolve_cell_value(0U, 28U).is_blank());
}

// ---------------------------------------------------------------------------
// Boundary of the change: only the bare reference standing as the entire
// formula spills. Materialising a grid-axis rectangle behind an operator or
// a scalar function argument would conjure millions of cells per operand,
// so those positions keep the top-left anchor projection.
// ---------------------------------------------------------------------------

TEST(WholeAxisSpill, RefusedFootprintIsDecidedWithoutBuildingTheRectangle) {
  // The answer for both refusal kinds is `#SPILL!` whether or not the
  // rectangle was built first, so the value alone cannot tell them apart.
  // What distinguishes them is the allocation: building a whole-column
  // result costs a full column of `Value`s, and a formula reachable from
  // untrusted input must not pay that to produce an error.
  Workbook wb = Workbook::create();
  SeedNumber(wb, 0U, 0U, 1.0);
  SeedNumber(wb, 1U, 0U, 2.0);
  SeedNumber(wb, 2U, 0U, 3.0);
  SeedNumber(wb, 499U, 25U, 7.0);
  const Sheet& sheet = wb.sheet(0);

  // Rectangle does not fit below row 2.
  std::size_t overflow_bytes = 0;
  const Value overflow = AdhocValueAndBytes(wb, sheet, 1U, 25U, "=A:A", &overflow_bytes);
  ASSERT_TRUE(overflow.is_error());
  EXPECT_EQ(overflow.as_error(), ErrorCode::Spill);
  EXPECT_LT(overflow_bytes, kWholeColumnBytes / 16U);

  // Rectangle fits, but Z500 occupies it.
  std::size_t blocked_bytes = 0;
  const Value blocked = AdhocValueAndBytes(wb, sheet, 0U, 25U, "=A:A", &blocked_bytes);
  ASSERT_TRUE(blocked.is_error());
  EXPECT_EQ(blocked.as_error(), ErrorCode::Spill);
  EXPECT_LT(blocked_bytes, kWholeColumnBytes / 16U);

  // Control: the same reference where the spill is admissible does build
  // the rectangle, which is what shows the bound above is discriminating
  // rather than trivially true for this formula.
  Workbook clear_wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(clear_wb.set_cell_value(0U, 0U, 0U, Value::number(1.0))));
  std::size_t spilled_bytes = 0;
  const Value spilled = AdhocValueAndBytes(clear_wb, clear_wb.sheet(0), 0U, 25U, "=A:A", &spilled_bytes);
  ASSERT_TRUE(spilled.is_array());
  EXPECT_GE(spilled_bytes, kWholeColumnBytes);
}

TEST(WholeAxisSpill, RefusedFootprintIsRecordedAndRetriedWhenTheBlockerGoes) {
  // The refusal is decided without materialising the rectangle, so it does
  // not pass through `commit_spill`. It still has to be recorded: the
  // remembered footprint is what lets the anchor be retried once the
  // blocker is cleared. A refusal that merely returned `#SPILL!` would
  // leave the anchor stranded, which is what this asserts is not happening.
  Workbook wb = Workbook::create();
  SeedNumber(wb, 2U, 0U, 3.0);
  SeedNumber(wb, 2U, 1U, 30.0);
  SeedNumber(wb, 4U, 25U, 9.0);
  Sheet& sheet = RecalcWith(wb, 4U, 0U, "=3:3");
  ASSERT_TRUE(sheet.resolve_cell_value(4U, 0U).is_error());
  ASSERT_EQ(sheet.resolve_cell_value(4U, 0U).as_error(), ErrorCode::Spill);

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 4U, 25U, Value::blank())));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  const SpillRegion* region = sheet.spill_region_at_anchor(4U, 0U);
  ASSERT_NE(region, nullptr);
  EXPECT_EQ(region->rows, 1U);
  EXPECT_EQ(region->cols, Sheet::kMaxCols);
  EXPECT_EQ(sheet.resolve_cell_value(4U, 0U).as_number(), 3.0);
  EXPECT_EQ(sheet.resolve_cell_value(4U, 1U).as_number(), 30.0);
}

TEST(WholeAxisSpill, WholeAxisBehindAnOperatorSpillsDeclaredRectangle) {
  // `=A:C+1` at Z1 spills the declared 1048576x3 rectangle; unused cells are
  // blank + 1 = 1.
  Workbook wb = Workbook::create();
  SeedNumber(wb, 0U, 0U, 1.0);
  SeedNumber(wb, 1U, 0U, 2.0);
  const Sheet& sheet = RecalcWith(wb, 0U, 25U, "=A:C+1");
  const SpillRegion* region = sheet.spill_region_at_anchor(0U, 25U);
  ASSERT_NE(region, nullptr);
  EXPECT_EQ(region->rows, Sheet::kMaxRows);
  EXPECT_EQ(region->cols, 3U);
  EXPECT_EQ(sheet.resolve_cell_value(0U, 25U).as_number(), 2.0);
  EXPECT_EQ(sheet.resolve_cell_value(1U, 25U).as_number(), 3.0);
  EXPECT_EQ(sheet.resolve_cell_value(2U, 25U).as_number(), 1.0);
  EXPECT_EQ(sheet.resolve_cell_value(0U, 26U).as_number(), 1.0);
  EXPECT_EQ(sheet.resolve_cell_value(Sheet::kMaxRows - 1U, 27U).as_number(), 1.0);
}

TEST(WholeAxisSpill, WholeAxisBehindAnOperatorBelowRowOneIsSpill) {
  // The same rectangle no longer fits measured from row 2.
  Workbook wb = Workbook::create();
  SeedNumber(wb, 0U, 0U, 1.0);
  const Sheet& sheet = RecalcWith(wb, 1U, 25U, "=A:C+1");
  const Value v = sheet.resolve_cell_value(1U, 25U);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Spill);
  EXPECT_EQ(sheet.spill_region_at_anchor(1U, 25U), nullptr);
}

TEST(WholeAxisSpill, WholeAxisBehindAnOperatorBlockedByAnOccupiedCellIsSpill) {
  Workbook wb = Workbook::create();
  SeedNumber(wb, 0U, 0U, 1.0);
  SeedNumber(wb, 600000U, 26U, 9.0);
  const Sheet& sheet = RecalcWith(wb, 0U, 25U, "=A:C+1");
  const Value v = sheet.resolve_cell_value(0U, 25U);
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Spill);
}

TEST(WholeAxisSpill, WholeAxisAsRangeAggregatorArgumentIsUnchanged) {
  // `SUM(A:A)` still reads the populated extent rather than 1,048,576
  // cells; range-aware dispatch intercepts the reference before the
  // spilling position is reached.
  Workbook wb = Workbook::create();
  SeedNumber(wb, 0U, 0U, 1.0);
  SeedNumber(wb, 1U, 0U, 2.0);
  SeedNumber(wb, 2U, 0U, 3.0);
  const Sheet& sheet = RecalcWith(wb, 0U, 25U, "=SUM(A:A)");
  const Value v = sheet.resolve_cell_value(0U, 25U);
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 6.0);
}

// ---------------------------------------------------------------------------
// A whole-axis reference passed to a function has its declared shape: two
// whole columns agree however far each is populated, and a positional read
// beyond the populated extent sees a blank cell rather than falling off the
// end of a trimmed rectangle.
// ---------------------------------------------------------------------------

// Column A holds 1..5, column B holds 10, 20, 30: the two whole columns are
// populated to different depths.
Workbook UnevenColumns() {
  Workbook wb = Workbook::create();
  for (std::uint32_t r = 0; r < 5U; ++r) {
    SeedNumber(wb, r, 0U, static_cast<double>(r + 1U));
  }
  for (std::uint32_t r = 0; r < 3U; ++r) {
    SeedNumber(wb, r, 1U, 10.0 * static_cast<double>(r + 1U));
  }
  return wb;
}

Value UnevenValue(const std::string& formula) {
  const Workbook wb = UnevenColumns();
  Arena arena;
  const Value v = evaluate_formula_text_array(wb, wb.sheet(0), 0U, 25U, formula, arena, default_registry());
  // Only scalar results are returned by value; arrays borrow the arena.
  EXPECT_FALSE(v.is_array()) << formula;
  return v;
}

void ExpectNumber(const Value& v, double expected, const std::string& formula) {
  ASSERT_TRUE(v.is_number()) << formula << " kind=" << static_cast<int>(v.kind());
  EXPECT_EQ(v.as_number(), expected) << formula;
}

TEST(WholeAxisArgumentShape, XlookupOverUnevenColumns) {
  ExpectNumber(UnevenValue("=XLOOKUP(2,A:A,B:B)"), 20.0, "XLOOKUP(2,A:A,B:B)");
  ExpectNumber(UnevenValue("=XLOOKUP(20,B:B,A:A)"), 2.0, "XLOOKUP(20,B:B,A:A)");
}

// A whole column's rows past its last value are blank keys, as a bounded range's are.
TEST(WholeAxisArgumentShape, TheBlankTailOfAWholeColumnIsAKey) {
  ExpectNumber(UnevenValue("=XMATCH(100,A:A,1)"), 6.0, "next larger");
  ExpectNumber(UnevenValue("=XMATCH(100,A1:A10,1)"), 6.0, "next larger, bounded");
  ExpectNumber(UnevenValue("=XMATCH(Y1,A:A)"), 6.0, "blank");
  ExpectNumber(UnevenValue("=XMATCH(100,A:A,1,-1)"), 1048576.0, "next larger from the end");
  ExpectNumber(UnevenValue("=XMATCH(Y1,A:A,0,-1)"), 1048576.0, "blank from the end");
  ExpectNumber(UnevenValue("=XMATCH(5,A:A,0,-1)"), 5.0, "a value from the end");

  // XLOOKUP answers from the return column at that row, however far the column is filled.
  Workbook wb = UnevenColumns();
  const auto lookup = [&wb](const char* formula) {
    Arena arena;
    const Value v = evaluate_formula_text_array(wb, wb.sheet(0), 0U, 25U, formula, arena, default_registry());
    EXPECT_FALSE(v.is_array() || v.is_text()) << formula;
    return v.is_number() ? v.as_number() : v.is_blank() ? 0.0 : -1.0;
  };
  EXPECT_EQ(lookup("=XLOOKUP(100,A:A,B:B,\"none\",1)"), 0.0);
  EXPECT_EQ(lookup("=XLOOKUP(Y1,A:A,B:B,\"none\")"), 0.0);
  EXPECT_EQ(lookup("=INDEX(XLOOKUP({100,2},A:A,B:B,\"none\",1),1)"), 0.0);
  for (std::uint32_t r = 3U; r < 8U; ++r) {
    SeedNumber(wb, r, 1U, 10.0 * static_cast<double>(r + 1U));
  }
  EXPECT_EQ(lookup("=XLOOKUP(100,A:A,B:B,\"none\",1)"), 60.0);
  EXPECT_EQ(lookup("=XLOOKUP(Y1,A:A,B:B,\"none\")"), 60.0);
  EXPECT_EQ(lookup("=INDEX(XLOOKUP({100,2},A:A,B:B,\"none\",1),1)"), 60.0);
}

TEST(WholeAxisArgumentShape, NamesOfUnevenColumnsReadAsTheColumns) {
  Workbook wb = UnevenColumns();
  const std::string sheet = wb.sheet(0).name();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("colA", sheet + "!$A:$A")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("colB", sheet + "!$B:$B")));
  for (const auto& [formula, expected] :
       {std::pair("=XLOOKUP(2,colA,colB)", 20.0), std::pair("=XLOOKUP(20,colB,colA)", 2.0),
        std::pair("=XLOOKUP(2,colA,B:B)", 20.0), std::pair("=SUMIFS(colB,colA,\">1\")", 50.0),
        std::pair("=SUMPRODUCT((colA>1)*colB)", 50.0)}) {
    Arena arena;
    const Value v = evaluate_formula_text_array(wb, wb.sheet(0), 0U, 25U, formula, arena, default_registry());
    ExpectNumber(v, expected, formula);
  }
}

TEST(WholeAxisArgumentShape, ConditionalAggregatesOverUnevenColumns) {
  ExpectNumber(UnevenValue("=SUMIFS(B:B,A:A,\">1\")"), 50.0, "SUMIFS(B:B,A:A,\">1\")");
  ExpectNumber(UnevenValue("=SUMIFS(A:A,B:B,\">10\")"), 5.0, "SUMIFS(A:A,B:B,\">10\")");
  ExpectNumber(UnevenValue("=COUNTIFS(A:A,\">1\",B:B,\">0\")"), 2.0, "COUNTIFS(A:A,\">1\",B:B,\">0\")");
  ExpectNumber(UnevenValue("=AVERAGEIFS(B:B,A:A,\">1\")"), 25.0, "AVERAGEIFS(B:B,A:A,\">1\")");
  ExpectNumber(UnevenValue("=MAXIFS(B:B,A:A,\">1\")"), 30.0, "MAXIFS(B:B,A:A,\">1\")");
  // Column C is empty: every row of A beyond the first matches `">1"` and
  // meets a blank C cell.
  ExpectNumber(UnevenValue("=COUNTIFS(A:A,\">1\",C:C,\"\")"), 4.0, "COUNTIFS(A:A,\">1\",C:C,\"\")");
  ExpectNumber(UnevenValue("=SUMPRODUCT((A:A>1)*B:B)"), 50.0, "SUMPRODUCT((A:A>1)*B:B)");
}

TEST(WholeAxisArgumentShape, ChisqTestCountsDegreesOfFreedomOverTheDeclaredColumns) {
  Workbook wb = Workbook::create();
  const double cells[2][4] = {{58.0, 11.0, 45.35, 23.65}, {35.0, 25.0, 47.65, 24.85}};
  for (std::uint32_t r = 0; r < 2U; ++r) {
    for (std::uint32_t c = 0; c < 4U; ++c) {
      SeedNumber(wb, r, c, cells[r][c]);
    }
  }
  Arena arena;
  for (const char* src : {"=CHISQ.TEST(A:B,C:D)", "=CHISQ.TEST(A:A,C:C)"}) {
    ExpectNumber(evaluate_formula_text_array(wb, wb.sheet(0), 0U, 25U, src, arena, default_registry()), 1.0, src);
  }
}

TEST(WholeAxisArgumentShape, AValueRangeOfSeveralColumnsStartsAtItsFirstCell) {
  Workbook wb = Workbook::create();
  const char* const keys[] = {"x", "y", "x"};
  for (std::uint32_t r = 0; r < 3U; ++r) {
    wb.sheet(0).set_cell_text(r, 0U, keys[r]);
    SeedNumber(wb, r, 1U, r + 1.0);
    SeedNumber(wb, r, 2U, 10.0 * (r + 1.0));
  }
  Arena arena;
  for (const auto& [src, expected] :
       {std::pair("=SUMIF(A1:A3,\"x\",B:C)", 4.0), std::pair("=SUMIF(A:A,\"x\",B:C)", 4.0),
        std::pair("=AVERAGEIF(A1:A3,\"x\",B:C)", 2.0), std::pair("=SUMIF(A1:A3,\"x\",B:B)", 4.0)}) {
    ExpectNumber(evaluate_formula_text_array(wb, wb.sheet(0), 0U, 25U, src, arena, default_registry()), expected, src);
  }
}

TEST(WholeAxisArgumentShape, TextJoinTakesDelimitersFromTheDeclaredColumn) {
  Workbook wb = Workbook::create();
  wb.sheet(0).set_cell_value(0U, 0U, Value::text("-"));
  wb.sheet(0).set_cell_value(1U, 0U, Value::text("+"));
  Arena arena;
  for (const char* src :
       {"=TEXTJOIN(A:A,FALSE,\"a\",\"b\",\"c\",\"d\")", "=TEXTJOIN(A1:A10,FALSE,\"a\",\"b\",\"c\",\"d\")"}) {
    const Value v = evaluate_formula_text_array(wb, wb.sheet(0), 0U, 25U, src, arena, default_registry());
    ASSERT_TRUE(v.is_text()) << src;
    EXPECT_EQ(v.as_text(), "a-b+cd") << src;
  }
}

TEST(WholeAxisArgumentShape, ABinarySearchRunsOverTheDeclaredColumn) {
  ExpectNumber(UnevenValue("=XMATCH(100,A:A,1,2)"), 6.0, "XMATCH(100,A:A,1,2)");
  ExpectNumber(UnevenValue("=XMATCH(3,A:A,0,2)"), 3.0, "XMATCH(3,A:A,0,2)");
  ExpectNumber(UnevenValue("=XMATCH(Y1,A:A,0,2)"), 6.0, "XMATCH(Y1,A:A,0,2)");
  EXPECT_EQ(UnevenValue("=XMATCH(0,A:A,-1,-2)"), Value::error(ErrorCode::NA));
}

TEST(WholeAxisArgumentShape, AColumnPairsWithACallMappedOverOne) {
  ExpectNumber(UnevenValue("=SUM(FILTER(A:A,ISNUMBER(B:B)))"), 6.0, "FILTER(A:A,ISNUMBER(B:B))");
  ExpectNumber(UnevenValue("=SUM(FILTER(A:B,LEN(A:A)>0))"), 75.0, "FILTER(A:B,LEN(A:A)>0)");
  ExpectNumber(UnevenValue("=SUM(FILTER(ABS(A:A),B:B>10))"), 5.0, "FILTER(ABS(A:A),B:B>10)");
  ExpectNumber(UnevenValue("=INDEX(SORTBY(A:A,LEN(B:B),-1),1,1)"), 1.0, "SORTBY(A:A,LEN(B:B),-1)");
  ExpectNumber(UnevenValue("=INDEX(HSTACK(A:A,LEN(B:B)),1048576,1)+7"), 7.0, "HSTACK(A:A,LEN(B:B))");
  ExpectNumber(UnevenValue("=SUM(FILTER(A:A,ISNUMBER(TRIM(B:B)*1)))"), 6.0, "FILTER(A:A,ISNUMBER(TRIM(B:B)*1))");
}

TEST(WholeAxisArgumentShape, FilterOverUnevenColumns) {
  const Workbook wb = UnevenColumns();
  Arena arena;
  const Value kept =
      evaluate_formula_text_array(wb, wb.sheet(0), 0U, 25U, "=FILTER(A:A,B:B>10)", arena, default_registry());
  ASSERT_TRUE(kept.is_array());
  ASSERT_EQ(kept.as_array_rows(), 2U);
  ASSERT_EQ(kept.as_array_cols(), 1U);
  EXPECT_EQ(kept.as_array_cells()[0].as_number(), 2.0);
  EXPECT_EQ(kept.as_array_cells()[1].as_number(), 3.0);

  // Rows 2..5 of A pass; B holds values in only two of them.
  const Value padded =
      evaluate_formula_text_array(wb, wb.sheet(0), 0U, 25U, "=FILTER(B:B,A:A>1)", arena, default_registry());
  ASSERT_TRUE(padded.is_array());
  ASSERT_EQ(padded.as_array_rows(), 4U);
  EXPECT_EQ(padded.as_array_cells()[0].as_number(), 20.0);
  EXPECT_EQ(padded.as_array_cells()[1].as_number(), 30.0);
  EXPECT_FALSE(padded.as_array_cells()[2].is_error());
  EXPECT_FALSE(padded.as_array_cells()[3].is_error());
}

TEST(WholeAxisArgumentShape, IndexMatchAcrossSheetsReadsPastThePopulatedExtent) {
  Workbook wb = Workbook::create();
  const std::size_t data = wb.add_sheet("Data");
  for (std::uint32_t r = 0; r < 5U; ++r) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(data, r, 0U, Value::number(static_cast<double>(r + 1U)))));
  }
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(data, 0U, 1U, Value::number(10.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(data, 1U, 1U, Value::number(20.0))));
  Arena arena;
  const Value hit = evaluate_formula_text_array(wb, wb.sheet(0), 0U, 0U, "=INDEX(Data!B:B,MATCH(2,Data!A:A,0))", arena,
                                                default_registry());
  ExpectNumber(hit, 20.0, "INDEX(Data!B:B,MATCH(2,Data!A:A,0))");
  // Data!B4 is blank: INDEX reads it, it does not fall off a trimmed column.
  const Value blank = evaluate_formula_text_array(wb, wb.sheet(0), 0U, 0U, "=INDEX(Data!B:B,MATCH(4,Data!A:A,0))",
                                                  arena, default_registry());
  ExpectNumber(blank, 0.0, "INDEX(Data!B:B,MATCH(4,Data!A:A,0))");
  // A two-column whole reference populated in one row is still two-dimensional.
  const Value row2 =
      evaluate_formula_text_array(wb, wb.sheet(0), 0U, 0U, "=INDEX(Data!A:B,2,2)", arena, default_registry());
  ExpectNumber(row2, 20.0, "INDEX(Data!A:B,2,2)");
}

TEST(WholeAxisArgumentShape, DeclaredShapeDecidesAgreementAndOrientation) {
  // `A:A` declares 1,048,576 rows, so it never pairs with a five-row range
  // even though column A holds exactly five values.
  const Value sumifs = UnevenValue("=SUMIFS(A1:A5,B:B,\">0\")");
  ASSERT_TRUE(sumifs.is_error());
  EXPECT_EQ(sumifs.as_error(), ErrorCode::Value);
  const Value xlookup = UnevenValue("=XLOOKUP(2,A:A,A1:A5)");
  ASSERT_TRUE(xlookup.is_error());
  EXPECT_EQ(xlookup.as_error(), ErrorCode::Value);

  // Only the first two rows of A:C hold values, yet the reference is taller
  // than wide: LOOKUP scans column A and returns from column C, and XLOOKUP
  // rejects it as two-dimensional.
  Workbook wb = Workbook::create();
  SeedNumber(wb, 0U, 0U, 1.0);
  SeedNumber(wb, 1U, 0U, 2.0);
  SeedNumber(wb, 0U, 2U, 10.0);
  SeedNumber(wb, 1U, 2U, 20.0);
  Arena arena;
  ExpectNumber(evaluate_formula_text_array(wb, wb.sheet(0), 0U, 25U, "=LOOKUP(2,A:C)", arena, default_registry()), 20.0,
               "LOOKUP(2,A:C)");
  const Value flat =
      evaluate_formula_text_array(wb, wb.sheet(0), 0U, 25U, "=XLOOKUP(1,A:B,C:C)", arena, default_registry());
  ASSERT_TRUE(flat.is_error());
  EXPECT_EQ(flat.as_error(), ErrorCode::Value);
}

TEST(WholeAxisArgumentShape, EmptyWholeColumnsStillHonourIfNotFound) {
  Workbook wb = Workbook::create();
  SeedNumber(wb, 0U, 25U, 1.0);
  Arena arena;
  const Value v =
      evaluate_formula_text_array(wb, wb.sheet(0), 0U, 24U, "=XLOOKUP(1,A:A,B:B,\"none\")", arena, default_registry());
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "none");
}

// Column A holds 1..700 and the reference spans A:XFD, so the rectangle the
// lookups name holds 700 * 16384 cells -- past the range-expansion ceiling --
// while the lookups only ever read one column and one cell.
Workbook WideTable() {
  Workbook wb = Workbook::create();
  for (std::uint32_t r = 0; r < 700U; ++r) {
    SeedNumber(wb, r, 0U, static_cast<double>(r + 1U));
    SeedNumber(wb, r, 1U, static_cast<double>(r + 1U) * 2.0);
  }
  return wb;
}

TEST(WholeAxisArgumentShape, LookupsOverAWideTableReadOnlyWhatTheyNeed) {
  const Workbook wb = WideTable();
  Arena arena;
  const auto eval = [&](const char* formula) {
    return evaluate_formula_text_array(wb, wb.sheet(0), 0U, 25U, formula, arena, default_registry());
  };
  ExpectNumber(eval("=VLOOKUP(650,A:XFD,2,FALSE)"), 1300.0, "VLOOKUP(650,A:XFD,2,FALSE)");
  ExpectNumber(eval("=VLOOKUP(650.5,A:XFD,1,TRUE)"), 650.0, "VLOOKUP(650.5,A:XFD,1,TRUE)");
  ExpectNumber(eval("=INDEX(A:XFD,650,2)"), 1300.0, "INDEX(A:XFD,650,2)");
  ExpectNumber(eval("=MATCH(650,A:A,0)"), 650.0, "MATCH(650,A:A,0)");
  // A 2-D whole reference is rejected by its shape without being read.
  const Value two_d = eval("=MATCH(650,A:XFD,0)");
  ASSERT_TRUE(two_d.is_error());
  EXPECT_EQ(two_d.as_error(), ErrorCode::NA);
  // The row-axis mirror: rows 1..1000 of a 10001-column table.
  Workbook row_wb = Workbook::create();
  for (std::uint32_t c = 0; c < 10001U; ++c) {
    ASSERT_TRUE(static_cast<bool>(row_wb.set_cell_value(0U, 0U, c, Value::number(static_cast<double>(c + 1U)))));
    ASSERT_TRUE(static_cast<bool>(row_wb.set_cell_value(0U, 1U, c, Value::number(static_cast<double>(c + 1U) * 3.0))));
  }
  const Value h = evaluate_formula_text_array(row_wb, row_wb.sheet(0), 1500U, 0U, "=HLOOKUP(7,1:1000,2,FALSE)", arena,
                                              default_registry());
  ExpectNumber(h, 21.0, "HLOOKUP(7,1:1000,2,FALSE)");
}

// A formula stored in its cell and reading that cell back, evaluated outside recalc as the stored formula: the
// cycle's only member is 0, whole, whether the read is a bare bounded rectangle or a whole axis inside an operation.
TEST(WholeAxisSpill, StoredFormulaReadingItsOwnCellIsZero) {
  const struct {
    std::uint32_t row;
    std::uint32_t col;
    const char* formula;
  } cases[] = {{1U, 1U, "=A1:C3"}, {0U, 0U, "=A:A+0"}};
  for (const auto& c : cases) {
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, c.row, c.col, c.formula)));
    Arena arena;
    parser::Parser p(std::string_view(c.formula).substr(1), arena);
    const parser::AstNode* root = p.parse();
    ASSERT_NE(root, nullptr) << c.formula;
    EvalState state;
    const EvalContext ctx =
        EvalContext(wb, wb.sheet(0), state).with_formula_cell(c.row, c.col).with_stored_formula_cell();
    const Value v = evaluate(*root, arena, default_registry(), ctx);
    ASSERT_TRUE(v.is_number()) << c.formula << " " << v.debug_to_string();
    EXPECT_EQ(v.as_number(), 0.0) << c.formula;

    const Sheet& sheet = RecalcWith(wb, c.row, c.col, c.formula);
    const Value recalculated = sheet.resolve_cell_value(c.row, c.col);
    ASSERT_TRUE(recalculated.is_number()) << c.formula << " " << recalculated.debug_to_string();
    EXPECT_EQ(recalculated.as_number(), 0.0) << c.formula;
    EXPECT_EQ(sheet.spill_region_at_anchor(c.row, c.col), nullptr) << c.formula;
  }
}

// A name, a LET name or a call standing for a whole column pairs with a written one of another filled length.
TEST(WholeAxisArgumentShape, ArrayFunctionsPairNamedAndReturnedColumns) {
  Workbook wb = UnevenColumns();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("colA", wb.sheet(0).name() + "!$A:$A")));
  for (const char* formula :
       {"=SUM(FILTER(colA,B:B>10))", "=SUM(FILTER(INDIRECT(\"A:A\"),B:B>10))", "=LET(a,A:A,SUM(FILTER(a,B:B>10)))",
        "=SUM(FILTER(A:A,(colA>1)*(B:B>10)))", "=SUM(TAKE(SORTBY(INDIRECT(\"A:A\"),B:B,-1),2))"}) {
    Arena arena;
    const Value v = evaluate_formula_text_array(wb, wb.sheet(0), 0U, 25U, formula, arena, default_registry());
    ExpectNumber(v, 5.0, formula);
  }
}

// SUMPRODUCT reads the overlap of two whole-column references as the column it is.
TEST(WholeAxisArgumentShape, SumproductReadsAWholeColumnIntersection) {
  for (const auto& [formula, expected] :
       {std::pair("=SUMPRODUCT(A:C B:B)", 60.0), std::pair("=SUMPRODUCT(A:C B:B,A:A)", 140.0),
        std::pair("=SUMPRODUCT(A1:C2 B:B)", 30.0), std::pair("=SUMPRODUCT(1:2 2:3)", 22.0)}) {
    ExpectNumber(UnevenValue(formula), expected, formula);
  }
}

// SUBTOTAL and AGGREGATE read a reference of many whole columns through a name or a call as they read a written one.
TEST(WholeAxisArgumentShape, AggregatesReadManyReturnedColumns) {
  for (const auto& [formula, expected] :
       {std::pair("=SUBTOTAL(9,A:X)", 75.0), std::pair("=LET(r,A:X,SUBTOTAL(9,r))", 75.0),
        std::pair("=SUBTOTAL(3,INDIRECT(\"A:X\"))", 8.0), std::pair("=AGGREGATE(4,6,OFFSET(A:X,0,0))", 30.0),
        std::pair("=LET(r,H:H,SUBTOTAL(9,r))", 0.0), std::pair("=LET(r,2:3,SUBTOTAL(9,r))", 55.0)}) {
    ExpectNumber(UnevenValue(formula), expected, formula);
  }
}

// A whole column a call returns keeps its declared shape and shares the walk length of the other columns.
TEST(WholeAxisArgumentShape, LookupsAndPairsReadReturnedColumnsAsWritten) {
  for (const auto& [formula, expected] :
       {std::pair("=LOOKUP(2,INDIRECT(\"A:B\"))", 20.0), std::pair("=LOOKUP(2,A:A,INDIRECT(\"B:B\"))", 20.0),
        std::pair("=XLOOKUP(2,A:A,INDIRECT(\"B:B\"))", 20.0), std::pair("=XLOOKUP(20,INDIRECT(\"B:B\"),A:A)", 2.0),
        std::pair("=SUMXMY2(A:A,INDIRECT(\"B:B\"))", 1134.0), std::pair("=SUMXMY2(A:A,B:B)", 1134.0),
        std::pair("=SLOPE(INDIRECT(\"B:B\"),A:A)", 10.0)}) {
    ExpectNumber(UnevenValue(formula), expected, formula);
  }
  const Value refused = UnevenValue("=LET(u,(A1:A2,A4:A5),CORREL(u,B1:B4))");
  ASSERT_TRUE(refused.is_error());
  EXPECT_EQ(refused.as_error(), ErrorCode::Value);
}

// An array of positions picks from the whole declared column, past its filled cells as well.
TEST(WholeAxisArgumentShape, IndexPicksPastTheFilledCellsOfAReturnedColumn) {
  for (const char* formula :
       {"=SUM(INDEX(A:A,{1;10}))", "=SUM(INDEX(INDIRECT(\"A:A\"),{1;10}))", "=SUM(INDEX(OFFSET(A:A,0,0),{1;10},1))",
        "=SUM(INDEX(INDIRECT(\"A:B\"),{1;1048576},{1,1}))/2"}) {
    ExpectNumber(UnevenValue(formula), 1.0, formula);
  }
  const Value outside = UnevenValue("=SUM(INDEX(INDEX(INDIRECT(\"A:A\"),{1;1048577}),2))");
  ASSERT_TRUE(outside.is_error()) << outside.debug_to_string();
  EXPECT_EQ(outside.as_error(), ErrorCode::Ref);
}

TEST(WholeAxisArgumentShape, AnEmptyColumnReadsAsBlankCells) {
  Workbook wb = UnevenColumns();
  Arena arena;
  const auto read = [&](const char* src) {
    return evaluate_formula_text_array(wb, wb.sheet(0), 0U, 25U, src, arena, default_registry());
  };
  EXPECT_EQ(read("=TEXTJOIN(H:H,TRUE,\"a\",\"b\")"), Value::text("ab"));
  EXPECT_EQ(read("=TEXTSPLIT(\"a-b\",H:H)"), Value::error(ErrorCode::Value));
  EXPECT_EQ(read("=TEXTSPLIT(\"a-b\",H1)"), Value::error(ErrorCode::Value));
}

}  // namespace
}  // namespace eval
}  // namespace formulon
