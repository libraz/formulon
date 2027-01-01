//
// Unit tests for the workbook recalc engine. The tests drive the engine
// indirectly through `Workbook::set_cell_*` / `Workbook::recalc` so the
// public mutation API and the engine stay in sync.

#include "eval/recalc_engine.h"

#include <algorithm>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <utility>
#include <vector>

#include "calc_settings.h"
#include "cell.h"
#include "defined_name.h"
#include "eval/builtin_names.h"
#include "eval/dep_extractor.h"
#include "eval/dep_graph.h"
#include "eval/dynamic_read_log.h"
#include "eval/function_registry.h"
#include "eval/host_call.h"
#include "eval/host_functions.h"
#include "eval/host_tokens.h"
#include "eval/scheduler.h"
#include "eval/volatile_tracker.h"
#include "gtest/gtest.h"
#include "merge_range.h"
#include "parser/ast.h"
#include "sheet.h"
#include "sheet_metadata.h"
#include "table.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "value.h"
#include "workbook.h"

namespace formulon::eval {
namespace {

// Returns the cached value at `(row, col)` on `sheet_index`, or
// `Value::blank()` when the cell is absent. Test-only convenience.
Value CellValue(const Workbook& wb, std::size_t sheet_index, std::uint32_t row, std::uint32_t col) {
  const Sheet& sheet = wb.sheet(sheet_index);
  if (const Cell* c = sheet.cell_at(row, col); c != nullptr) {
    return c->cached_value;
  }
  return Value::blank();
}

// Whether `owner` reads `target` directly or through the virtual node of a
// compact rectangle it watches.
bool ReadsThroughGraph(const DepGraph& graph, CellNodeId owner, CellNodeId target) {
  for (const CellNodeId dependency : graph.dependencies_of(owner)) {
    if (dependency == target) {
      return true;
    }
    if (is_range_node(dependency)) {
      const auto inner = graph.dependencies_of(dependency);
      if (std::find(inner.begin(), inner.end(), target) != inner.end()) {
        return true;
      }
    }
  }
  return false;
}

TEST(RecalcEngine, SimpleLinearChainEvaluatesInOrder) {
  Workbook wb = Workbook::create();
  // A1 = 1, A2 = =A1+1. After recalc, A2 should hold 2.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 0U, Value::number(1.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 0U, "=A1+1")));

  auto stats = wb.recalc(default_registry());
  ASSERT_TRUE(static_cast<bool>(stats));
  // A2 was the only formula; one evaluation expected. (No volatile cells.)
  EXPECT_EQ(stats.value().cells_evaluated, 1u);
  EXPECT_EQ(stats.value().volatile_cells, 0u);
  EXPECT_EQ(stats.value().cycle_cells, 0u);

  Value v = CellValue(wb, 0U, 1U, 0U);
  ASSERT_TRUE(v.is_number()) << "A2 expected to be a number";
  EXPECT_EQ(v.as_number(), 2.0);
}

TEST(RecalcEngine, EveryDirtyFormulaIsEvaluatedOnceWithOrWithoutEdges) {
  // C1 has no graph edges; A2:A3 chain off A1. Full and partial recalc each evaluate every formula exactly once.
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 0U, Value::number(1.0))));  // A1
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 0U, "=A1+1")));           // A2
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 2U, 0U, "=A2+1")));           // A3
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 2U, "=1+1")));            // C1
  auto full = wb.recalc(default_registry());
  ASSERT_TRUE(static_cast<bool>(full));
  EXPECT_EQ(full.value().cells_evaluated, 3U);
  EXPECT_EQ(CellValue(wb, 0U, 2U, 0U).as_number(), 3.0);

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 0U, Value::number(5.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 2U, "=2+2")));
  const auto partial = wb.partial_recalc(default_registry(), SheetCellRange{0U, 0U, 2U, 0U, 2U});
  ASSERT_TRUE(static_cast<bool>(partial)) << partial.error().message();
  EXPECT_EQ(partial.value().cells_evaluated, 3U);
  EXPECT_EQ(CellValue(wb, 0U, 2U, 0U).as_number(), 7.0);
  EXPECT_EQ(CellValue(wb, 0U, 0U, 2U).as_number(), 4.0);
}

TEST(RecalcEngine, UpstreamLiteralChangePropagates) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 0U, Value::number(1.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 0U, "=A1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));

  // Now mutate A1 -> 2; A2 must re-evaluate to 3 on the next pass.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 0U, Value::number(2.0))));
  auto stats = wb.recalc(default_registry());
  ASSERT_TRUE(static_cast<bool>(stats));
  // Only A2 is a formula cell; the literal A1 is not counted in
  // cells_evaluated (it is not evaluated, only re-stored).
  EXPECT_EQ(stats.value().cells_evaluated, 1u);

  Value v = CellValue(wb, 0U, 1U, 0U);
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 3.0);
}

TEST(RecalcEngine, WholeColumnDependencyTracksNewValuesAndFormulas) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 0U, Value::number(1.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=SUM(A:A)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellValue(wb, 0U, 0U, 1U).as_number(), 1.0);

  // A2 did not exist when B1 was registered. Its write must still dirty B1
  // without promoting B1 to the real volatile set.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 0U, Value::number(2.0))));
  auto value_stats = wb.recalc(default_registry());
  ASSERT_TRUE(static_cast<bool>(value_stats));
  EXPECT_EQ(value_stats.value().volatile_cells, 0U);
  EXPECT_EQ(CellValue(wb, 0U, 0U, 1U).as_number(), 3.0);

  // A3 is a newly added formula inside the range. Registration creates an
  // ordering edge so B1 observes its fresh value in the same recalc pass.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 2U, 0U, "=A1+A2")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellValue(wb, 0U, 2U, 0U).as_number(), 3.0);
  EXPECT_EQ(CellValue(wb, 0U, 0U, 1U).as_number(), 6.0);
}

// Drives the ordering contract for a whole-column reference — registered as
// one compact rectangle spanning every row — in one of the two registration
// orders. `D1` is the literal both the interior formula and the aggregate
// ultimately read. Registering the aggregate first is the case where the
// ordering edge has to be acquired after the fact, when the interior formula
// appears inside a rectangle that is already being watched.
void AssertWholeColumnOrdering(bool aggregate_first) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 3U, Value::number(10.0))));  // D1

  const auto write_aggregate = [&wb]() {
    return static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=SUM(A:A)"));  // B1
  };
  const auto write_interior = [&wb]() {
    return static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=D1+1"));  // A1
  };
  if (aggregate_first) {
    ASSERT_TRUE(write_aggregate());
    ASSERT_TRUE(write_interior());
  } else {
    ASSERT_TRUE(write_interior());
    ASSERT_TRUE(write_aggregate());
  }

  auto initial = wb.recalc(default_registry());
  ASSERT_TRUE(static_cast<bool>(initial));
  EXPECT_EQ(CellValue(wb, 0U, 0U, 0U).as_number(), 11.0);
  EXPECT_EQ(CellValue(wb, 0U, 0U, 1U).as_number(), 11.0);

  EXPECT_TRUE(ReadsThroughGraph(wb.recalc_engine().dep_graph(), CellNodeId{0U, 0U, 1U}, CellNodeId{0U, 0U, 0U}));

  // One pass must refresh A1 before B1 reads it; a missing ordering edge
  // leaves B1 on the previous value for a whole recalc.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 3U, Value::number(20.0))));
  auto updated = wb.recalc(default_registry());
  ASSERT_TRUE(static_cast<bool>(updated));
  EXPECT_EQ(CellValue(wb, 0U, 0U, 0U).as_number(), 21.0);
  EXPECT_EQ(CellValue(wb, 0U, 0U, 1U).as_number(), 21.0);
}

TEST(RecalcEngine, WholeColumnOrderingEdgeRefreshesFormulaBeforeAggregateInBothRegistrationOrders) {
  AssertWholeColumnOrdering(/*aggregate_first=*/false);
  AssertWholeColumnOrdering(/*aggregate_first=*/true);
}

TEST(RecalcEngine, MultiColumnWholeRangeDirtiesOnFarColumnWrite) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 999U, 2U, Value::number(4.0))));  // C1000
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 3U, "=SUM(A:C)")));         // D1

  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellValue(wb, 0U, 0U, 3U).as_number(), 4.0);

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 999U, 2U, Value::number(9.0))));
  auto stats = wb.recalc(default_registry());
  ASSERT_TRUE(static_cast<bool>(stats));
  EXPECT_EQ(stats.value().cells_evaluated, 1U);
  EXPECT_EQ(CellValue(wb, 0U, 0U, 3U).as_number(), 9.0);
}

TEST(RecalcEngine, WholeRowDependencyTracksNewValues) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 0U, Value::number(1.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 0U, "=SUM(1:1)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 2U, Value::number(4.0))));
  auto stats = wb.recalc(default_registry());
  ASSERT_TRUE(static_cast<bool>(stats));
  EXPECT_EQ(stats.value().volatile_cells, 0U);
  EXPECT_EQ(CellValue(wb, 0U, 1U, 0U).as_number(), 5.0);
}

// Drives the ordering contract for a bounded rectangle wide enough to be
// registered compactly, in one of the two registration orders. `D1` is the
// literal both the interior formula and the aggregate ultimately read.
void AssertLargeRangeOrdering(bool aggregate_first) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 3U, Value::number(10.0))));  // D1

  const auto write_aggregate = [&wb]() {
    return static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=SUM(A1:A60000)"));  // B1
  };
  const auto write_interior = [&wb]() {
    return static_cast<bool>(wb.set_cell_formula(0U, 5000U, 0U, "=D1+1"));  // A5001
  };
  if (aggregate_first) {
    ASSERT_TRUE(write_aggregate());
    ASSERT_TRUE(write_interior());
  } else {
    ASSERT_TRUE(write_interior());
    ASSERT_TRUE(write_aggregate());
  }

  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellValue(wb, 0U, 5000U, 0U).as_number(), 11.0);
  EXPECT_EQ(CellValue(wb, 0U, 0U, 1U).as_number(), 11.0);

  // The ordering edge exists in the graph even though the rectangle's cells
  // do not: Tarjan needs it to refresh A5001 before B1 in one pass.
  EXPECT_TRUE(ReadsThroughGraph(wb.recalc_engine().dep_graph(), CellNodeId{0U, 0U, 1U}, CellNodeId{0U, 5000U, 0U}));

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 3U, Value::number(20.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellValue(wb, 0U, 5000U, 0U).as_number(), 21.0);
  EXPECT_EQ(CellValue(wb, 0U, 0U, 1U).as_number(), 21.0);
}

TEST(RecalcEngine, LargeRangeAggregateRecalcsWhenAnInteriorLiteralChanges) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 0U, Value::number(1.0))));   // A1
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=SUM(A1:A60000)")));  // B1
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellValue(wb, 0U, 0U, 1U).as_number(), 1.0);

  // A40001 did not exist when B1 was registered, and the rectangle owns no
  // per-cell edge to it. The compact watcher must still wake B1 — without
  // making it volatile.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 40000U, 0U, Value::number(5.0))));
  auto stats = wb.recalc(default_registry());
  ASSERT_TRUE(static_cast<bool>(stats));
  EXPECT_EQ(stats.value().volatile_cells, 0U);
  EXPECT_EQ(CellValue(wb, 0U, 0U, 1U).as_number(), 6.0);
}

TEST(RecalcEngine, SparseFullColumnRangeUsesStoredRowsForContentTrace) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 0U, Value::number(1.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, Sheet::kMaxRows - 1U, 0U, Value::number(2.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=SUM(A1:A1048576)")));

  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellValue(wb, 0U, 0U, 1U).as_number(), 3.0);

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, Sheet::kMaxRows - 1U, 0U, Value::number(5.0))));
  auto stats = wb.recalc(default_registry());
  ASSERT_TRUE(static_cast<bool>(stats));
  EXPECT_EQ(stats.value().cells_evaluated, 1U);
  EXPECT_EQ(CellValue(wb, 0U, 0U, 1U).as_number(), 6.0);

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 499U, 0U, Value::number(3.0))));
  const std::vector<CellNodeId> trace = wb.recalc_engine().compact_range_precedents_of(CellNodeId{0U, 0U, 1U}, wb);
  ASSERT_EQ(trace.size(), 3U);
  EXPECT_EQ(trace[0].row, 0U);
  EXPECT_EQ(trace[1].row, 499U);
  EXPECT_EQ(trace[2].row, Sheet::kMaxRows - 1U);
}

TEST(RecalcEngine, LargeRangeAggregateOrdersAgainstInteriorFormulaInBothRegistrationOrders) {
  AssertLargeRangeOrdering(/*aggregate_first=*/true);
  AssertLargeRangeOrdering(/*aggregate_first=*/false);
}

TEST(RecalcEngine, LargeRangeAggregateDropsWatcherWhenOwnerBecomesLiteral) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 0U, Value::number(1.0))));   // A1
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=SUM(A1:A60000)")));  // B1
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellValue(wb, 0U, 0U, 1U).as_number(), 1.0);

  // Overwriting the watcher with a literal must retire its rectangle;
  // otherwise every later write inside the range would keep dirtying a cell
  // that no longer reads it.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 1U, Value::number(99.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 40000U, 0U, Value::number(5.0))));
  auto stats = wb.recalc(default_registry());
  ASSERT_TRUE(static_cast<bool>(stats));
  EXPECT_EQ(stats.value().cells_evaluated, 0U);
  EXPECT_EQ(CellValue(wb, 0U, 0U, 1U).as_number(), 99.0);
}

TEST(RecalcEngine, LargeRangeGraphFootprintIsIndependentOfArea) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 0U, Value::number(1.0))));      // A1
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 59999U, 1U, Value::number(2.0))));  // B60000
  const std::size_t before = wb.recalc_engine().dep_graph().node_count();

  // 120,000 cells, none of which may become a graph node: registration cost
  // is bounded by the formula text plus one rectangle. Only the watcher
  // itself is counted; the rectangle's virtual node is not a cell.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 3U, "=SUM(A1:B60000)")));  // D1
  EXPECT_EQ(wb.recalc_engine().dep_graph().node_count(), before + 1U);

  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellValue(wb, 0U, 0U, 3U).as_number(), 3.0);
  EXPECT_EQ(wb.recalc_engine().dep_graph().node_count(), before + 1U);
}

void AssertPhantomOnlySpillSequence(Workbook& wb, bool producer_first) {
  wb.set_excel_profile(mac_365_ja_jp_profile());
  auto install_watcher = [&] { ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 2U, "=SUM(B:B)"))); };
  auto install_producer = [&] { ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 0U, "=SEQUENCE(3,2)"))); };
  if (producer_first) {
    install_producer();
    install_watcher();
  } else {
    install_watcher();
    install_producer();
  }

  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellValue(wb, 0U, 0U, 2U).as_number(), 12.0);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 0U, "=SEQUENCE(3,2,10)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellValue(wb, 0U, 0U, 2U).as_number(), 39.0);

  // Replacing the producer with a scalar formula that reads the aggregate
  // must clear the old spill-derived edge before SCC construction. The
  // aggregate sees an empty B column and the producer then reads its fresh
  // zero, without a false #REF! cycle.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 0U, "=C1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellValue(wb, 0U, 0U, 2U).as_number(), 0.0);
  EXPECT_EQ(CellValue(wb, 0U, 1U, 0U).as_number(), 1.0);

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 0U, "=1")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellValue(wb, 0U, 0U, 2U).as_number(), 0.0);
  EXPECT_FALSE(wb.recalc_engine().dep_graph().has_dependency_source(CellNodeId{0U, 0U, 2U}, CellNodeId{0U, 1U, 0U},
                                                                    DepGraph::DependencySource::kSpillFootprint));
}

TEST(RecalcEngine, PhantomOnlySpillRangeWatcherWorksWatcherFirst) {
  Workbook wb = Workbook::create();
  AssertPhantomOnlySpillSequence(wb, false);
}

TEST(RecalcEngine, PhantomOnlySpillRangeWatcherWorksProducerFirst) {
  Workbook wb = Workbook::create();
  AssertPhantomOnlySpillSequence(wb, true);
}

// An anchor inside a watched rectangle needs no edge of its own: every watcher shares the rectangle's node.
TEST(RecalcEngine, ASpillAnchoredInsideAWatchedRangeAddsNoEdges) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  constexpr std::uint32_t kRows = 4U;
  for (std::uint32_t r = 0; r < kRows; ++r) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, r, 3U, "=SUM(A:B)")));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, r, 0U, "=SEQUENCE(1,2)")));
  }
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellValue(wb, 0U, 3U, 3U).as_number(), 12.0);
  EXPECT_EQ(wb.recalc_engine().dep_graph().source_edge_count(DepGraph::DependencySource::kSpillFootprint), 0U);

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=SEQUENCE(1,2,10)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellValue(wb, 0U, 0U, 3U).as_number(), 30.0);
  EXPECT_EQ(CellValue(wb, 0U, 3U, 3U).as_number(), 30.0);

  // A literal in the way leaves the anchor #SPILL! and the readers follow it.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 1U, Value::number(5.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellValue(wb, 0U, 3U, 3U).as_error(), ErrorCode::Spill);
}

TEST(RecalcEngine, CrossSheetPhantomOnlySpillRangeWatcherUpdates) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  wb.add_sheet("Producer");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=SUM(Producer!B:B)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(1U, 1U, 0U, "=SEQUENCE(3,2)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellValue(wb, 0U, 0U, 0U).as_number(), 12.0);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(1U, 1U, 0U, "=SEQUENCE(3,2,10)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellValue(wb, 0U, 0U, 0U).as_number(), 39.0);
}

TEST(RecalcEngine, PhantomOnlySpillWholeRowWatcherUpdates) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  // A2 is outside row 3, while the second row of its 2x3 spill contributes
  // three phantom-only cells to the compact whole-row dependency.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 0U, "=SEQUENCE(2,3)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 3U, 3U, "=SUM(3:3)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellValue(wb, 0U, 3U, 3U).as_number(), 15.0);

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 0U, "=SEQUENCE(2,3,10)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellValue(wb, 0U, 3U, 3U).as_number(), 42.0);
}

TEST(RecalcEngine, UnregisteringSpillProducerDirtiesRangeWatcherBeforeEdgeRemoval) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 2U, "=SUM(B:B)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 0U, "=SEQUENCE(3,2)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 0U, "bad formula")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellValue(wb, 0U, 0U, 2U).as_number(), 0.0);
}

TEST(RecalcEngine, DefinedNameReindexClearsStaleSpillFootprint) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("MAKE", "SEQUENCE(3,2)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 0U, "=MAKE")));      // A2
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 2U, "=SUM(B:B)")));  // C1

  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellValue(wb, 0U, 0U, 2U).as_number(), 12.0);

  // Retargeting the name from an array producer to a scalar formula must
  // invalidate its old committed spill before graph re-registration. The
  // aggregate then sees an empty B column, while A2 observes C1's fresh zero.
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("MAKE", "C1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellValue(wb, 0U, 0U, 2U).as_number(), 0.0);
  EXPECT_EQ(CellValue(wb, 0U, 1U, 0U).as_number(), 1.0);
  EXPECT_TRUE(wb.sheet(0).committed_spill_footprints().empty());
}

TEST(RecalcEngine, IterationLimitRetainsLastApproximation) {
  Workbook wb = Workbook::create();
  // Manual mode: the explicit recalc is the only solve.
  wb.set_calc_mode(CalcMode::kManual);
  // A1 converges to 2 but cannot do so in one sweep. The engine must retain
  // that first finite approximation instead of overwriting it with #NUM!.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=(A1+2)/2")));
  IterativeOptions options;
  options.enabled = true;
  options.max_iterations = 1U;
  options.max_change = 1e-12;
  wb.set_iterative_options(options);

  auto stats = wb.recalc(default_registry());
  ASSERT_TRUE(static_cast<bool>(stats));
  EXPECT_EQ(stats.value().cycle_cells, 1U);
  const Value value = CellValue(wb, 0U, 0U, 0U);
  ASSERT_TRUE(value.is_number());
  EXPECT_EQ(value.as_number(), 1.0);
}

TEST(RecalcEngine, IterativeStopRuleIsWorkbookWide) {
  // The fast cycle (A1) keeps sweeping until the slow one (B1) meets the
  // change threshold, so it ends at exactly 2 instead of at its own stop.
  Workbook wb = Workbook::create();
  // Manual mode: the explicit recalc is the only solve.
  wb.set_calc_mode(CalcMode::kManual);
  IterativeOptions options;
  options.enabled = true;
  options.max_iterations = 100U;
  options.max_change = 0.001;
  wb.set_iterative_options(options);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=A1/2+1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=B1*0.9+1")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  double slow = 0.0;
  for (int sweep = 0; sweep < 100; ++sweep) {
    const double next = slow * 0.9 + 1.0;
    const bool done = std::fabs(next - slow) < 0.001;
    slow = next;
    if (done) {
      break;
    }
  }
  EXPECT_EQ(CellValue(wb, 0U, 0U, 0U).as_number(), 2.0);
  EXPECT_EQ(CellValue(wb, 0U, 0U, 1U).as_number(), slow);
}

TEST(RecalcEngine, IterativeCycleAloneStopsAtItsOwnThreshold) {
  Workbook wb = Workbook::create();
  // Manual mode: the explicit recalc is the only solve.
  wb.set_calc_mode(CalcMode::kManual);
  IterativeOptions options;
  options.enabled = true;
  options.max_iterations = 100U;
  options.max_change = 0.001;
  wb.set_iterative_options(options);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=A1/2+1")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellValue(wb, 0U, 0U, 0U).as_number(), 1.9990234375);
}

TEST(RecalcEngine, IterativePairSweepsInCellOrder) {
  // A1 reads B1 and B1 reads A1: each sweep updates A1 first, then B1 from
  // the fresh A1. Mac Excel's values after the entry sweep and one Calculate.
  Workbook wb = Workbook::create();
  // Manual mode: the explicit recalc is the only solve.
  wb.set_calc_mode(CalcMode::kManual);
  IterativeOptions options;
  options.enabled = true;
  options.max_iterations = 100U;
  options.max_change = 0.001;
  wb.set_iterative_options(options);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=B1*0.9+1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=A1*0.9+1")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellValue(wb, 0U, 0U, 0U).as_number(), 9.99630011514965);
  EXPECT_EQ(CellValue(wb, 0U, 0U, 1U).as_number(), 9.996670103634685);
}

TEST(RecalcEngine, DirectCycleFreezesAtZero) {
  Workbook wb = Workbook::create();
  // A1 = =A2, A2 = =A1. Both cells participate in a 2-element cycle SCC
  // and have no prior value.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=A2")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 0U, "=A1")));

  auto stats = wb.recalc(default_registry());
  ASSERT_TRUE(static_cast<bool>(stats));
  EXPECT_EQ(stats.value().cycle_cells, 2u);
  EXPECT_EQ(stats.value().cells_evaluated, 0u);

  Value a1 = CellValue(wb, 0U, 0U, 0U);
  Value a2 = CellValue(wb, 0U, 1U, 0U);
  ASSERT_TRUE(a1.is_number());
  EXPECT_EQ(a1.as_number(), 0.0);
  ASSERT_TRUE(a2.is_number());
  EXPECT_EQ(a2.as_number(), 0.0);
}

TEST(RecalcEngine, VolatileCellReexecutesEveryRecalc) {
  Workbook wb = Workbook::create();
  // NOW() is a volatile function: every recalc pass should re-execute
  // the cell, regardless of upstream changes. We do not check the cell's
  // value (NOW returns the current time), only that the engine reports
  // the volatile cell was evaluated.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=NOW()")));
  auto stats1 = wb.recalc(default_registry());
  ASSERT_TRUE(static_cast<bool>(stats1));
  EXPECT_EQ(stats1.value().volatile_cells, 1u);
  EXPECT_EQ(stats1.value().cells_evaluated, 1u);

  // Second recalc with no mutations: NOW() must still re-execute.
  auto stats2 = wb.recalc(default_registry());
  ASSERT_TRUE(static_cast<bool>(stats2));
  EXPECT_EQ(stats2.value().volatile_cells, 1u);
  EXPECT_EQ(stats2.value().cells_evaluated, 1u);
}

TEST(RecalcEngine, RegistrationRecordsTheVolatilityClass) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=RAND()")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 0U, "=INDIRECT(\"B1\")")));
  // Both classes in one formula: the dynamic read is the binding one.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 2U, 0U, "=RAND()+OFFSET(B1,1,0)")));

  const VolatileTracker& volatiles = wb.recalc_engine().volatiles();
  EXPECT_EQ(volatiles.size(), 3u);
  EXPECT_TRUE(volatiles.contains(CellNodeId{0U, 0U, 0U}));
  EXPECT_FALSE(volatiles.contains_dynamic_reference(CellNodeId{0U, 0U, 0U}));
  EXPECT_TRUE(volatiles.contains_dynamic_reference(CellNodeId{0U, 1U, 0U}));
  EXPECT_TRUE(volatiles.contains_dynamic_reference(CellNodeId{0U, 2U, 0U}));
}

TEST(RecalcEngine, RewritingAwayADynamicReferenceDropsTheClass) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=INDIRECT(\"B1\")")));
  ASSERT_TRUE(wb.recalc_engine().volatiles().contains_dynamic_reference(CellNodeId{0U, 0U, 0U}));

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=RAND()")));
  EXPECT_TRUE(wb.recalc_engine().volatiles().contains(CellNodeId{0U, 0U, 0U}));
  EXPECT_FALSE(wb.recalc_engine().volatiles().contains_dynamic_reference(CellNodeId{0U, 0U, 0U}));

  // A rewrite to a non-volatile formula drops the cell entirely.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=1+1")));
  EXPECT_FALSE(wb.recalc_engine().volatiles().contains(CellNodeId{0U, 0U, 0U}));
}

TEST(RecalcEngine, CrossSheetReferencePropagatesValue) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");

  // Sheet2!A1 = 42; Sheet1!A1 = =Sheet2!A1.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(1U, 0U, 0U, Value::number(42.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=Sheet2!A1")));

  auto stats = wb.recalc(default_registry());
  ASSERT_TRUE(static_cast<bool>(stats));
  EXPECT_EQ(stats.value().cells_evaluated, 1u);

  Value v = CellValue(wb, 0U, 0U, 0U);
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 42.0);

  // Mutate the upstream cross-sheet cell; the local formula must recompute.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(1U, 0U, 0U, Value::number(99.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));

  v = CellValue(wb, 0U, 0U, 0U);
  ASSERT_TRUE(v.is_number());
  EXPECT_EQ(v.as_number(), 99.0);
}

TEST(RecalcEngine, DepGraphAccessibleForInspection) {
  // Lightweight sanity: the engine exposes its dep graph via
  // `recalc_engine().dep_graph()` and that graph reports the registered
  // edge after `set_cell_formula`.
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 0U, Value::number(1.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 0U, "=A1+1")));

  const DepGraph& graph = wb.recalc_engine().dep_graph();
  // A2 (row=1, col=0) reads A1 (row=0, col=0).
  std::vector<CellNodeId> deps = graph.dependencies_of(CellNodeId{0U, 1U, 0U});
  ASSERT_EQ(deps.size(), 1u);
  EXPECT_EQ(deps[0], (CellNodeId{0U, 0U, 0U}));
}

TEST(RecalcEngine, FormulaUpdateRewritesDependencies) {
  // Re-registering a formula must drop the old edges. Start with =A1+1, then
  // overwrite with =B1+1 and verify the dep graph no longer points at A1.
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 0U, "=A1+1")));
  {
    const DepGraph& g = wb.recalc_engine().dep_graph();
    auto deps = g.dependencies_of(CellNodeId{0U, 1U, 0U});
    ASSERT_EQ(deps.size(), 1u);
    EXPECT_EQ(deps[0], (CellNodeId{0U, 0U, 0U}));
  }
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 0U, "=B1+1")));
  {
    const DepGraph& g = wb.recalc_engine().dep_graph();
    auto deps = g.dependencies_of(CellNodeId{0U, 1U, 0U});
    ASSERT_EQ(deps.size(), 1u);
    EXPECT_EQ(deps[0], (CellNodeId{0U, 0U, 1U}));  // B1 == col 1
  }
}

// `A1:INDEX(C1:C10,3)` reads the box A1:C3, so column B -- named nowhere in
// the formula text -- must still reach D1.
TEST(RecalcEngine, DynamicRangeEndpointTracksCellsInsideTheBox) {
  Workbook wb = Workbook::create();
  for (std::uint32_t r = 0; r < 3U; ++r) {
    for (std::uint32_t c = 0; c < 3U; ++c) {
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, r, c, Value::number(1.0))));
    }
  }
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 3U, "=SUM(A1:INDEX(C1:C10,3))")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellValue(wb, 0U, 0U, 3U).as_number(), 9.0);

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 1U, Value::number(11.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellValue(wb, 0U, 0U, 3U).as_number(), 19.0);

  // A formula inside the box is ordered before D1 within one pass.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 1U, "=E1*2")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 4U, Value::number(5.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellValue(wb, 0U, 0U, 3U).as_number(), 18.0);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 4U, Value::number(50.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellValue(wb, 0U, 1U, 1U).as_number(), 100.0);
  EXPECT_EQ(CellValue(wb, 0U, 0U, 3U).as_number(), 108.0);
}

// On Excel 365 (Mac 16.113.2, ja-JP): none of these is circular.
TEST(RecalcEngine, PositionOfOwnCellIsNotACycle) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=ROWS(A:A)")));      // A1
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 0U, "=ROWS(A:A)")));      // A2
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 4U, 0U, "=ROWS($A$1:A5)")));  // A5
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=ROW(B1)")));        // B1
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 2U, "=COLUMN(C1)")));     // C1
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 5U, "=ISREF(F1)")));      // F1
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 2U, 6U, "=AREAS(G1:G5)")));   // G3
  auto stats = wb.recalc(default_registry());
  ASSERT_TRUE(static_cast<bool>(stats));
  EXPECT_EQ(stats.value().cycle_cells, 0U);
  EXPECT_EQ(CellValue(wb, 0U, 0U, 0U).as_number(), 1048576.0);
  EXPECT_EQ(CellValue(wb, 0U, 1U, 0U).as_number(), 1048576.0);
  EXPECT_EQ(CellValue(wb, 0U, 4U, 0U).as_number(), 5.0);
  EXPECT_EQ(CellValue(wb, 0U, 0U, 1U).as_number(), 1.0);
  EXPECT_EQ(CellValue(wb, 0U, 0U, 2U).as_number(), 3.0);
  const Value isref = CellValue(wb, 0U, 0U, 5U);
  ASSERT_TRUE(isref.is_boolean());
  EXPECT_TRUE(isref.as_boolean());
  EXPECT_EQ(CellValue(wb, 0U, 2U, 6U).as_number(), 1.0);
}

// A compact rectangle that covers its own watcher reads the watcher, exactly
// as the flattened small-rectangle path does. Excel 365 (Mac 16.113.2,
// ja-JP) flags E5 as the circular reference.
TEST(RecalcEngine, CompactRangeCoveringItsOwnerIsACycle) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 4U, Value::number(1.0))));  // E1
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 4U, 4U, "=SUM(E1:E2000)")));  // E5
  auto stats = wb.recalc(default_registry());
  ASSERT_TRUE(static_cast<bool>(stats));
  EXPECT_EQ(stats.value().cycle_cells, 1U);
}

// A small rectangle that covers its own watcher flattens into a direct
// self-edge, which alone makes the watcher a cycle.
TEST(RecalcEngine, FlattenedRangeCoveringItsOwnerIsASelfEdgeCycle) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 0U, Value::number(1.0))));  // A1
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 0U, "=SUM(A1:A3)")));     // A2
  const DepGraph& graph = wb.recalc_engine().dep_graph();
  const CellNodeId a2{0U, 1U, 0U};
  const std::vector<CellNodeId> dependencies = graph.dependencies_of(a2);
  ASSERT_NE(std::find(dependencies.begin(), dependencies.end(), a2), dependencies.end());
  EXPECT_TRUE(is_cyclic_component(std::vector<CellNodeId>{a2}, graph));
  auto stats = wb.recalc(default_registry());
  ASSERT_TRUE(static_cast<bool>(stats));
  EXPECT_EQ(stats.value().cycle_cells, 1U);

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 0U, "=SUM(A1)")));
  EXPECT_FALSE(graph.has_self_edges());
  EXPECT_FALSE(is_cyclic_component(std::vector<CellNodeId>{a2}, graph));
}

// N watchers of one rectangle over M formulas inside it cost N stored edges
// into the rectangle's shared node, not N x M; the node reads the M formulas
// through the sheet's formula membership.
TEST(RecalcEngine, SharedCompactRangeKeepsEdgesLinear) {
  constexpr std::uint32_t kRows = 50U;
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 3U, Value::number(1.0))));  // D1
  for (std::uint32_t r = 0; r < kRows; ++r) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, r, 0U, "=$D$1")));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, r, 1U, "=COUNTIF(A:A,1)")));
  }
  const DepGraph& graph = wb.recalc_engine().dep_graph();
  // Each A cell reads D1 and each B cell reads the shared node, which reads
  // each A cell.
  EXPECT_EQ(graph.source_edge_count(DepGraph::DependencySource::kAuthored), 2U * kRows);
  EXPECT_EQ(graph.node_count(), 2U * kRows + 1U);
  const std::vector<CellNodeId> watched = graph.dependencies_of(CellNodeId{0U, 0U, 1U});
  ASSERT_EQ(watched.size(), 1U);
  EXPECT_EQ(graph.dependencies_of(watched.front()).size(), kRows);

  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellValue(wb, 0U, kRows - 1U, 1U).as_number(), static_cast<double>(kRows));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 3U, Value::number(2.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(CellValue(wb, 0U, 0U, 1U).as_number(), 0.0);
  EXPECT_EQ(CellValue(wb, 0U, kRows - 1U, 1U).as_number(), 0.0);
}

TEST(RecalcEngine, LastWatcherReleasesTheRangeNode) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=1")));         // A1
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=SUM(A:A)")));  // B1
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 1U, "=SUM(A:A)")));  // B2
  const DepGraph& graph = wb.recalc_engine().dep_graph();
  ASSERT_EQ(graph.dependents_of(CellNodeId{0U, 0U, 0U}).size(), 1U);

  // One watcher left keeps the node; the last one retires it.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 1U, Value::number(5.0))));
  EXPECT_EQ(graph.dependents_of(CellNodeId{0U, 0U, 0U}).size(), 1U);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 1U, Value::number(6.0))));
  EXPECT_TRUE(graph.dependents_of(CellNodeId{0U, 0U, 0U}).empty());
  EXPECT_TRUE(graph.empty());
}

// Repeated writes under one rectangle mark its watchers once, yet a watcher
// registered after that marking, without being dirtied itself, is still
// reached by the next write even after an earlier watcher's removal moves it.
TEST(RecalcEngine, RangeWatcherMarkingReachesWatchersAddedSinceTheLastWrite) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=COUNT(A:A)")));  // B1
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 1U, "=COUNT(A:A)")));  // B2
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  RecalcEngine& engine = wb.recalc_engine();
  const CellNodeId b1{0U, 0U, 1U};
  const CellNodeId b2{0U, 1U, 1U};
  const CellNodeId b3{0U, 2U, 1U};

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 0U, Value::number(1.0))));
  EXPECT_TRUE(engine.dirty().contains(b1));
  EXPECT_TRUE(engine.dirty().contains(b2));

  Arena arena;
  const parser::AstNode* ast = parse_formula_entry("COUNT(A:A)", arena);
  ASSERT_NE(ast, nullptr);
  engine.register_formula(b3, *ast, wb);
  ASSERT_FALSE(engine.dirty().contains(b3));
  engine.unregister_formula(b1);

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U, 0U, Value::number(2.0))));
  EXPECT_TRUE(engine.dirty().contains(b3));
}

// ---------------------------------------------------------------------------
// Parallel scheduler contracts shared with the serial engine
// ---------------------------------------------------------------------------

TEST(SchedulerContract, ArenaExhaustionAbortsThePassWithOutOfMemory) {
  // An allocation failure during evaluation is a resource error, not a
  // formula result: the pass must surface `kOutOfMemory` instead of
  // committing the degraded value, exactly as `RecalcEngine::recalc` does.
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=SEQUENCE(1000)")));

  SchedulerConfig tiny;
  tiny.num_threads = 1U;
  tiny.max_arena_bytes = 4096U;  // far below the 1,000-cell result
  SchedulerStats tiny_stats;
  auto exhausted = recalc_parallel(wb, tiny, &tiny_stats);
  ASSERT_FALSE(static_cast<bool>(exhausted)) << "a pass that ran out of arena must not report success";
  EXPECT_EQ(exhausted.error().code, FormulonErrorCode::kOutOfMemory);

  // The same workbook under the default ceiling completes and commits.
  SchedulerConfig roomy;
  roomy.num_threads = 1U;
  SchedulerStats roomy_stats;
  ASSERT_TRUE(static_cast<bool>(recalc_parallel(wb, roomy, &roomy_stats)));
  EXPECT_EQ(roomy_stats.cells_evaluated, 1u);
  EXPECT_EQ(CellValue(wb, 0U, 0U, 0U).as_number(), 1.0);
}

TEST(SchedulerContract, SccPhaseWalksOnlyTheDirtySubgraph) {
  // The SCC phase is scoped to the dirty induced subgraph, like the serial
  // engine's `tarjan_scc_subset` call. A one-cell edit to a workbook with
  // many registered formulas must submit one node to Tarjan, not the whole
  // registered graph.
  Workbook wb = Workbook::create();
  constexpr std::uint32_t kFormulaCount = 200U;
  for (std::uint32_t row = 0; row < kFormulaCount; ++row) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, row, 0U, Value::number(static_cast<double>(row)))));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row, 1U, "=A" + std::to_string(row + 1U) + "+1")));
  }
  SchedulerConfig cfg;
  cfg.num_threads = 1U;
  // The first pass is dirty everywhere: each literal and each formula.
  SchedulerStats warmup;
  ASSERT_TRUE(static_cast<bool>(recalc_parallel(wb, cfg, &warmup)));
  EXPECT_EQ(warmup.scc_nodes_considered, 2U * kFormulaCount);

  // Touch one input: the dirty closure is that literal plus the one formula
  // reading it, whatever the registered graph's size.
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 0U, Value::number(42.0))));
  SchedulerStats incremental;
  ASSERT_TRUE(static_cast<bool>(recalc_parallel(wb, cfg, &incremental)));
  EXPECT_EQ(incremental.scc_nodes_considered, 2u) << "Tarjan must not walk the whole registered graph";
  EXPECT_EQ(incremental.cells_evaluated, 1u);
  EXPECT_EQ(CellValue(wb, 0U, 0U, 1U).as_number(), 43.0);
}

// The deepest trees the parser accepts evaluate on pool workers, not only on
// the calling thread whose stack is the process's main one.
TEST(SchedulerContract, DeepestAcceptedFormulasEvaluateOnWorkers) {
  std::string signs = "=";
  signs.append(parser::kMaxOperatorNesting, '-');
  signs.append("A1");
  std::string ifs = "=";
  for (std::uint32_t i = 0; i < parser::kMaxFunctionNesting; ++i) {
    ifs.append("IF(A1=0,0,");
  }
  ifs.append(parser::kMaxGroupingParenDepth, '(');
  ifs.append("A1");
  ifs.append(parser::kMaxGroupingParenDepth, ')');
  ifs.append(parser::kMaxFunctionNesting, ')');

  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 0U, Value::number(7.0))));
  constexpr std::uint32_t kRows = 8U;
  for (std::uint32_t row = 0; row < kRows; ++row) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row, 1U, signs)));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row, 2U, ifs)));
  }
  SchedulerConfig cfg;
  cfg.num_threads = 4U;
  SchedulerStats stats;
  ASSERT_TRUE(static_cast<bool>(wb.recalc_parallel(default_registry(), cfg, &stats)));
  EXPECT_GE(stats.parallel_steps, 1U) << "the formulas never reached the worker pool";
  for (std::uint32_t row = 0; row < kRows; ++row) {
    // An even sign run and every IF's else branch leave A1's 7 unchanged.
    for (const std::uint32_t col : {1U, 2U}) {
      const Value v = CellValue(wb, 0U, row, col);
      ASSERT_TRUE(v.is_number()) << "row " << row << " col " << col << ": " << v.debug_to_string();
      EXPECT_EQ(v.as_number(), 7.0) << "row " << row << " col " << col;
    }
  }
}

// ---------------------------------------------------------------------------
// A formula reading one spilled cell depends on the spill's anchor.
// ---------------------------------------------------------------------------

enum class SpillReadDriver { kSerial, kParallel };

void RecalcSpillBook(Workbook& wb, SpillReadDriver driver) {
  if (driver == SpillReadDriver::kSerial) {
    ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
    return;
  }
  SchedulerConfig cfg;
  cfg.num_threads = 2U;
  ASSERT_TRUE(static_cast<bool>(wb.recalc_parallel(default_registry(), cfg, nullptr)));
}

void SetFormula(Workbook& wb, std::uint32_t row, std::uint32_t col, const char* text) {
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row, col, text))) << text;
}

double NumberAt(const Workbook& wb, std::uint32_t row, std::uint32_t col) {
  const Value v = CellValue(wb, 0U, row, col);
  EXPECT_TRUE(v.is_number()) << v.debug_to_string();
  return v.is_number() ? v.as_number() : -1.0;
}

enum class CycleDriver { kSerial, kParallel, kPartial, kFull, kFullParallel };

void RunCycleRecalc(Workbook& wb, CycleDriver driver) {
  if (driver == CycleDriver::kParallel) {
    SchedulerConfig cfg;
    cfg.num_threads = 2U;
    const auto result = wb.recalc_parallel(default_registry(), cfg, nullptr);
    ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  } else if (driver == CycleDriver::kFullParallel) {
    SchedulerConfig cfg;
    cfg.num_threads = 2U;
    const auto result = wb.recalc_full_parallel(default_registry(), cfg, nullptr);
    ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  } else if (driver == CycleDriver::kFull) {
    const auto result = wb.recalc_full(default_registry());
    ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  } else if (driver == CycleDriver::kPartial) {
    const auto result = wb.partial_recalc(default_registry(), SheetCellRange{0U, 0U, 0U, 0U, 3U});
    ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  } else {
    const auto result = wb.recalc(default_registry());
    ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  }
}

std::vector<CellNodeId> CycleMarks(const Workbook& wb, std::uint32_t sheet_id = 0U) {
  std::vector<CellNodeId> cells;
  wb.recalc_engine().cycle_mark_cells(sheet_id, &cells);
  return cells;
}

bool HasCycleMark(const std::vector<CellNodeId>& cells, CellNodeId cell) {
  return std::find(cells.begin(), cells.end(), cell) != cells.end();
}

void AssertClosingEntryHoldsZeroOthersKeep(CycleDriver driver) {
  Workbook wb = Workbook::create();
  SetFormula(wb, 0U, 0U, "=B1+1");
  RunCycleRecalc(wb, CycleDriver::kSerial);
  EXPECT_EQ(NumberAt(wb, 0U, 0U), 1.0);

  SetFormula(wb, 0U, 1U, "=A1+1");
  RunCycleRecalc(wb, driver);
  EXPECT_EQ(NumberAt(wb, 0U, 0U), 1.0);
  EXPECT_EQ(NumberAt(wb, 0U, 1U), 0.0);

  SetFormula(wb, 0U, 2U, "=A1+1");
  SetFormula(wb, 0U, 3U, "=B1*2");
  RunCycleRecalc(wb, driver);
  EXPECT_EQ(NumberAt(wb, 0U, 2U), 0.0);
  EXPECT_EQ(NumberAt(wb, 0U, 3U), 0.0);
  const std::vector<CellNodeId> marks{{0U, 0U, 0U}, {0U, 0U, 1U}, {0U, 0U, 2U}, {0U, 0U, 3U}};
  EXPECT_EQ(CycleMarks(wb), marks);

  // Another recalc through the same entry keeps the frozen values and marks.
  RunCycleRecalc(wb, driver);
  EXPECT_EQ(NumberAt(wb, 0U, 0U), 1.0);
  EXPECT_EQ(NumberAt(wb, 0U, 1U), 0.0);
  EXPECT_EQ(NumberAt(wb, 0U, 2U), 0.0);
  EXPECT_EQ(NumberAt(wb, 0U, 3U), 0.0);
  EXPECT_EQ(CycleMarks(wb), marks);
}

TEST(CycleFreeze, ClosingEntryHoldsZeroOthersKeepSerial) {
  AssertClosingEntryHoldsZeroOthersKeep(CycleDriver::kSerial);
}

TEST(CycleFreeze, ClosingEntryHoldsZeroOthersKeepParallel) {
  AssertClosingEntryHoldsZeroOthersKeep(CycleDriver::kParallel);
}

TEST(CycleFreeze, ClosingEntryHoldsZeroOthersKeepPartial) {
  AssertClosingEntryHoldsZeroOthersKeep(CycleDriver::kPartial);
}

TEST(CycleFreeze, ClosingEntryHoldsZeroOthersKeepFull) {
  AssertClosingEntryHoldsZeroOthersKeep(CycleDriver::kFull);
}

TEST(CycleFreeze, ClosingEntryHoldsZeroOthersKeepFullParallel) {
  AssertClosingEntryHoldsZeroOthersKeep(CycleDriver::kFullParallel);
}

void AssertReentryResetsToZero(CycleDriver driver) {
  Workbook wb = Workbook::create();
  SetFormula(wb, 0U, 0U, "=B1+1");
  RunCycleRecalc(wb, CycleDriver::kSerial);
  EXPECT_EQ(NumberAt(wb, 0U, 0U), 1.0);

  SetFormula(wb, 0U, 1U, "=A1+1");
  RunCycleRecalc(wb, driver);
  EXPECT_EQ(NumberAt(wb, 0U, 0U), 1.0);
  EXPECT_EQ(NumberAt(wb, 0U, 1U), 0.0);

  SetFormula(wb, 0U, 0U, "=B1+1");
  RunCycleRecalc(wb, driver);
  EXPECT_EQ(NumberAt(wb, 0U, 0U), 0.0);
  EXPECT_EQ(NumberAt(wb, 0U, 1U), 0.0);
  SetFormula(wb, 0U, 1U, "=A1+1");
  RunCycleRecalc(wb, driver);
  EXPECT_EQ(NumberAt(wb, 0U, 0U), 0.0);
  EXPECT_EQ(NumberAt(wb, 0U, 1U), 0.0);
}

TEST(CycleFreeze, ReentryResetsToZeroSerial) {
  AssertReentryResetsToZero(CycleDriver::kSerial);
}

TEST(CycleFreeze, ReentryResetsToZeroParallel) {
  AssertReentryResetsToZero(CycleDriver::kParallel);
}

void AssertReadAcyclicStaticCycleEvaluatesNormally(CycleDriver driver) {
  Workbook wb = Workbook::create();
  SetFormula(wb, 0U, 0U, "=IF(FALSE,B1,1)");
  SetFormula(wb, 0U, 1U, "=A1+1");
  RunCycleRecalc(wb, driver);
  EXPECT_EQ(NumberAt(wb, 0U, 0U), 1.0);
  EXPECT_EQ(NumberAt(wb, 0U, 1U), 2.0);
  EXPECT_TRUE(CycleMarks(wb).empty());
}

TEST(CycleFreeze, ReadAcyclicStaticCycleEvaluatesNormallySerial) {
  AssertReadAcyclicStaticCycleEvaluatesNormally(CycleDriver::kSerial);
}

TEST(CycleFreeze, ReadAcyclicStaticCycleEvaluatesNormallyParallel) {
  AssertReadAcyclicStaticCycleEvaluatesNormally(CycleDriver::kParallel);
}

struct ReadNextState {
  std::size_t calls = 0U;
};

HostCallOutcome ReadNextValue(HostCall& call, void* user_data) {
  auto& state = *static_cast<ReadNextState*>(user_data);
  const bool value = (state.calls++ % 2U) == 0U;
  const auto result = call.set_result_value(Value::boolean(value));
  return result ? HostCallOutcome::kOk : HostCallOutcome::kFailed;
}

TEST(CycleFreeze, SettleExhaustionFreezesTheWholeComponent) {
  Workbook wb = Workbook::create();
  ReadNextState state;
  HostFunctionSpec spec;
  spec.name = "READNEXTFN";
  spec.callback = &ReadNextValue;
  spec.user_data = &state;
  ASSERT_TRUE(static_cast<bool>(wb.add_host_function(std::move(spec))));
  SetFormula(wb, 0U, 0U, "=IF(READNEXTFN(),B1,1)");
  SetFormula(wb, 0U, 1U, "=IF(READNEXTFN(),A1,2)");
  const auto result = wb.recalc(default_registry());
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_EQ(result.value().cycle_cells, 2U);
  EXPECT_EQ(result.value().cells_evaluated, 0U);
  EXPECT_GT(state.calls, 2U);
  EXPECT_EQ(NumberAt(wb, 0U, 0U), 0.0);
  EXPECT_EQ(NumberAt(wb, 0U, 1U), 0.0);
  EXPECT_EQ(CycleMarks(wb), (std::vector<CellNodeId>{{0U, 0U, 0U}, {0U, 0U, 1U}}));
}

TEST(CycleFreeze, NonMembersReevaluateInReadOrder) {
  Workbook wb = Workbook::create();
  SetFormula(wb, 0U, 0U, "=IF(B1=0,C1,B1)");
  SetFormula(wb, 0U, 1U, "=A1+1");
  SetFormula(wb, 0U, 2U, "=D1+1");
  SetFormula(wb, 0U, 3U, "=IF(TRUE,E1,A1)");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 4U, Value::number(5.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 1U, Value::number(0.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(NumberAt(wb, 0U, 0U), 6.0);
  EXPECT_EQ(NumberAt(wb, 0U, 2U), 6.0);
  EXPECT_EQ(NumberAt(wb, 0U, 3U), 5.0);

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 4U, Value::number(50.0))));
  SetFormula(wb, 0U, 1U, "=A1+1");
  const auto result = wb.recalc(default_registry());
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_EQ(result.value().cycle_cells, 2U);
  EXPECT_EQ(NumberAt(wb, 0U, 0U), 6.0);
  EXPECT_EQ(NumberAt(wb, 0U, 1U), 0.0);
  EXPECT_EQ(NumberAt(wb, 0U, 2U), 51.0);
  EXPECT_EQ(NumberAt(wb, 0U, 3U), 50.0);
}

TEST(CycleFreeze, NeverSpilledArrayAnchorFreezesAtZero) {
  Workbook wb = Workbook::create();
  SetFormula(wb, 0U, 0U, "=B1+1");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  SetFormula(wb, 0U, 1U, "=A1+1");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(NumberAt(wb, 0U, 0U), 1.0);
  EXPECT_EQ(NumberAt(wb, 0U, 1U), 0.0);

  SetFormula(wb, 0U, 5U, "=SEQUENCE(2)+A1*0");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  const Sheet& sheet = wb.sheet(0U);
  EXPECT_EQ(NumberAt(wb, 0U, 5U), 0.0);
  EXPECT_EQ(sheet.spill_region_at_anchor(0U, 5U), nullptr);
  EXPECT_TRUE(sheet.resolve_cell_value(1U, 5U).is_blank());
  EXPECT_TRUE(HasCycleMark(CycleMarks(wb), CellNodeId{0U, 0U, 5U}));
}

struct CycleTouchState {
  std::uint64_t token = 0U;
};

HostCallOutcome StartCycleTouch(HostCall& call, void* user_data) {
  auto& state = *static_cast<CycleTouchState*>(user_data);
  const auto token = call.create_token();
  if (!token) {
    return HostCallOutcome::kFailed;
  }
  state.token = token.value();
  return HostCallOutcome::kOk;
}

void CancelCycleTouch(std::uint64_t, void*) {}

TEST(CycleFreeze, DiscardRestoresErrorDetailAndHostTouches) {
  Workbook wb = Workbook::create();
  CycleTouchState state;
  HostFunctionSpec spec;
  spec.name = "TOUCHFN";
  spec.mode = HostFunctionMode::kStream;
  spec.callback = &StartCycleTouch;
  spec.user_data = &state;
  spec.on_cancel = &CancelCycleTouch;
  ASSERT_TRUE(static_cast<bool>(wb.add_host_function(std::move(spec))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 1U, Value::boolean(true))));
  SetFormula(wb, 0U, 0U, "=IF(B1,TOUCHFN(),OFFSET(A1,0,0))");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  const CellNodeId cell{0U, 0U, 0U};
  const std::vector<std::uint64_t> prior_touches = wb.host_tokens().capture_touches(cell);
  ASSERT_EQ(prior_touches.size(), 1U);
  EXPECT_EQ(prior_touches.front(), state.token);
  ASSERT_TRUE(CellValue(wb, 0U, 0U, 0U).is_error());
  EXPECT_EQ(CellValue(wb, 0U, 0U, 0U).as_error(), ErrorCode::Busy);

  CellErrorDetail detail;
  detail.code = ErrorCode::Busy;
  detail.shape = CellErrorDetail::Shape::kSubType;
  detail.sub_type = 7U;
  wb.sheet(0U).set_error_detail(0U, 0U, detail);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 1U, Value::boolean(false))));
  const auto result = wb.recalc(default_registry());
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  const Value frozen = CellValue(wb, 0U, 0U, 0U);
  ASSERT_TRUE(frozen.is_error()) << frozen.debug_to_string();
  EXPECT_EQ(frozen.as_error(), ErrorCode::Busy);
  const std::optional<CellErrorDetail> restored = wb.sheet(0U).error_detail_at(0U, 0U);
  ASSERT_TRUE(restored.has_value());
  EXPECT_EQ(restored->code, ErrorCode::Busy);
  EXPECT_EQ(restored->shape, CellErrorDetail::Shape::kSubType);
  EXPECT_EQ(restored->sub_type, 7U);
  EXPECT_EQ(wb.host_tokens().capture_touches(cell), prior_touches);
}

void AssertValueReadersFreeze(CycleDriver driver) {
  Workbook wb = Workbook::create();
  const std::size_t other = wb.add_sheet("Other");
  SetFormula(wb, 0U, 0U, "=B1+1");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  SetFormula(wb, 0U, 4U, "=A1+6");
  SetFormula(wb, 0U, 7U, "=E1+1");
  SetFormula(wb, 1U, 7U, "=E1+2");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(other, 0U, 0U, "=Sheet1!H1+10")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(NumberAt(wb, 0U, 4U), 7.0);
  EXPECT_EQ(NumberAt(wb, 0U, 7U), 8.0);
  EXPECT_EQ(NumberAt(wb, 1U, 7U), 9.0);
  EXPECT_EQ(CellValue(wb, other, 0U, 0U), Value::number(18.0));

  SetFormula(wb, 0U, 1U, "=A1+1");
  RunCycleRecalc(wb, driver);
  EXPECT_EQ(NumberAt(wb, 0U, 0U), 1.0);
  EXPECT_EQ(NumberAt(wb, 0U, 1U), 0.0);
  EXPECT_EQ(NumberAt(wb, 0U, 4U), 7.0);
  EXPECT_EQ(NumberAt(wb, 0U, 7U), 8.0);
  EXPECT_EQ(NumberAt(wb, 1U, 7U), 9.0);
  EXPECT_EQ(CellValue(wb, other, 0U, 0U), Value::number(18.0));

  SetFormula(wb, 0U, 9U, "=A1+1");
  SetFormula(wb, 1U, 9U, "=J1+1");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(other, 0U, 1U, "=Sheet1!J1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(NumberAt(wb, 0U, 9U), 0.0);
  EXPECT_EQ(NumberAt(wb, 1U, 9U), 0.0);
  EXPECT_EQ(CellValue(wb, other, 0U, 1U), Value::number(0.0));
  const std::vector<CellNodeId> marks{{0U, 0U, 0U}, {0U, 0U, 1U}, {0U, 0U, 4U}, {0U, 0U, 7U},
                                      {0U, 0U, 9U}, {0U, 1U, 7U}, {0U, 1U, 9U}};
  const auto other_id = static_cast<std::uint16_t>(other);
  const std::vector<CellNodeId> other_marks{{other_id, 0U, 0U}, {other_id, 0U, 1U}};
  EXPECT_EQ(CycleMarks(wb), marks);
  EXPECT_EQ(CycleMarks(wb, other_id), other_marks);

  // Another recalc through the same entry keeps the frozen values and marks.
  RunCycleRecalc(wb, driver);
  EXPECT_EQ(NumberAt(wb, 0U, 4U), 7.0);
  EXPECT_EQ(NumberAt(wb, 0U, 9U), 0.0);
  EXPECT_EQ(NumberAt(wb, 1U, 9U), 0.0);
  EXPECT_EQ(CellValue(wb, other, 0U, 0U), Value::number(18.0));
  EXPECT_EQ(CellValue(wb, other, 0U, 1U), Value::number(0.0));
  EXPECT_EQ(CycleMarks(wb), marks);
  EXPECT_EQ(CycleMarks(wb, other_id), other_marks);
}

TEST(CycleReaders, ValueReadersFreezeSerial) {
  AssertValueReadersFreeze(CycleDriver::kSerial);
}

TEST(CycleReaders, ValueReadersFreezeParallel) {
  AssertValueReadersFreeze(CycleDriver::kParallel);
}

TEST(CycleReaders, ValueReadersFreezeFull) {
  AssertValueReadersFreeze(CycleDriver::kFull);
}

TEST(CycleReaders, ValueReadersFreezeFullParallel) {
  AssertValueReadersFreeze(CycleDriver::kFullParallel);
}

void AssertRangeAndSpillChildReadersFreeze(CycleDriver driver) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 1U, Value::number(5.0))));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 10U, Value::number(1.0))));
  SetFormula(wb, 0U, 0U, "=SEQUENCE(2)+B1");
  SetFormula(wb, 0U, 5U, "=SUM(A1:B1)");
  SetFormula(wb, 0U, 6U, "=A2*10+K1");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(wb.sheet(0U).resolve_cell_value(1U, 0U), Value::number(7.0));
  EXPECT_EQ(NumberAt(wb, 0U, 5U), 11.0);
  EXPECT_EQ(NumberAt(wb, 0U, 6U), 71.0);

  // A computed F1 would be 6 and G1 72; both keep their prior values.
  SetFormula(wb, 0U, 1U, "=A1+1");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 10U, Value::number(2.0))));
  RunCycleRecalc(wb, driver);
  EXPECT_EQ(NumberAt(wb, 0U, 0U), 6.0);
  EXPECT_EQ(wb.sheet(0U).resolve_cell_value(1U, 0U), Value::number(7.0));
  EXPECT_EQ(NumberAt(wb, 0U, 1U), 0.0);
  EXPECT_EQ(NumberAt(wb, 0U, 5U), 11.0);
  EXPECT_EQ(NumberAt(wb, 0U, 6U), 71.0);

  // Readers entered after the cycle closed hold 0 rather than 2 and 12.
  SetFormula(wb, 0U, 7U, "=COUNTA(A1:B1)");
  SetFormula(wb, 0U, 8U, "=A2+5");
  RunCycleRecalc(wb, driver);
  EXPECT_EQ(NumberAt(wb, 0U, 7U), 0.0);
  EXPECT_EQ(NumberAt(wb, 0U, 8U), 0.0);
  EXPECT_EQ(CycleMarks(wb), (std::vector<CellNodeId>{
                                {0U, 0U, 0U}, {0U, 0U, 1U}, {0U, 0U, 5U}, {0U, 0U, 6U}, {0U, 0U, 7U}, {0U, 0U, 8U}}));
}

TEST(CycleReaders, RangeAndSpillChildReadersFreezeSerial) {
  AssertRangeAndSpillChildReadersFreeze(CycleDriver::kSerial);
}

TEST(CycleReaders, RangeAndSpillChildReadersFreezeParallel) {
  AssertRangeAndSpillChildReadersFreeze(CycleDriver::kParallel);
}

TEST(CycleReaders, NonValueReadersEvaluateNormally) {
  Workbook wb = Workbook::create();
  SetFormula(wb, 0U, 0U, "=B1+1");
  SetFormula(wb, 0U, 1U, "=A1+1");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  SetFormula(wb, 0U, 2U, "=ISFORMULA(A1)");
  SetFormula(wb, 0U, 3U, "=ROW(A1)");
  SetFormula(wb, 0U, 4U, "=LEN(FORMULATEXT(A1))");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  const Value is_formula = CellValue(wb, 0U, 0U, 2U);
  ASSERT_TRUE(is_formula.is_boolean()) << is_formula.debug_to_string();
  EXPECT_TRUE(is_formula.as_boolean());
  EXPECT_EQ(NumberAt(wb, 0U, 3U), 1.0);
  EXPECT_EQ(NumberAt(wb, 0U, 4U), 5.0);
  EXPECT_EQ(CycleMarks(wb), (std::vector<CellNodeId>{{0U, 0U, 0U}, {0U, 0U, 1U}}));
}

TEST(CycleReaders, UnblockedReaderLosesItsMark) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 2U, Value::boolean(true))));
  SetFormula(wb, 0U, 0U, "=B1+1");
  SetFormula(wb, 0U, 4U, "=IF(C1,A1+1,5)");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(NumberAt(wb, 0U, 4U), 2.0);
  SetFormula(wb, 0U, 1U, "=A1+1");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(NumberAt(wb, 0U, 4U), 2.0);
  EXPECT_TRUE(HasCycleMark(CycleMarks(wb), CellNodeId{0U, 0U, 4U}));

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 2U, Value::boolean(false))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(NumberAt(wb, 0U, 4U), 5.0);
  EXPECT_FALSE(HasCycleMark(CycleMarks(wb), CellNodeId{0U, 0U, 4U}));
}

TEST(CycleReaders, BrokenCycleReleasesItsReadersInTheSameRecalc) {
  Workbook wb = Workbook::create();
  SetFormula(wb, 0U, 0U, "=B1+1");
  SetFormula(wb, 0U, 2U, "=A1+5");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  SetFormula(wb, 0U, 1U, "=A1+1");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(NumberAt(wb, 0U, 2U), 6.0);
  EXPECT_TRUE(HasCycleMark(CycleMarks(wb), CellNodeId{0U, 0U, 2U}));

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 1U, Value::number(10.0))));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(NumberAt(wb, 0U, 0U), 11.0);
  EXPECT_EQ(NumberAt(wb, 0U, 2U), 16.0);
  EXPECT_TRUE(CycleMarks(wb).empty());
}

TEST(CycleReaders, SeedOnlyCellNeverBecomesAHit) {
  Workbook wb = Workbook::create();
  SetFormula(wb, 0U, 0U, "=IF(TRUE,1,A1)");
  SetFormula(wb, 0U, 1U, "=A1+5");
  const auto result = wb.recalc(default_registry());
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_GT(result.value().observed_cells, 0U);
  EXPECT_EQ(result.value().cycle_cells, 0U);
  EXPECT_EQ(NumberAt(wb, 0U, 0U), 1.0);
  EXPECT_EQ(NumberAt(wb, 0U, 1U), 6.0);
  EXPECT_TRUE(CycleMarks(wb).empty());
}

void AssertOnSolveRecordsReadMembersAndMarkedReaders(CycleDriver driver);

TEST(CycleReaders, OnSolveRecordsReadMembersAndMarkedReaders) {
  AssertOnSolveRecordsReadMembersAndMarkedReaders(CycleDriver::kSerial);
}

TEST(CycleReaders, OnSolveRecordsReadMembersAndMarkedReadersParallel) {
  AssertOnSolveRecordsReadMembersAndMarkedReaders(CycleDriver::kParallel);
}

void AssertOnSolveRecordsReadMembersAndMarkedReaders(CycleDriver driver) {
  Workbook wb = Workbook::create();
  IterativeOptions options;
  options.enabled = true;
  options.max_iterations = 100U;
  options.max_change = 0.001;
  wb.set_iterative_options(options);
  SetFormula(wb, 0U, 23U, "=(X1+6)/2");
  SetFormula(wb, 0U, 24U, "=X1+1");
  SetFormula(wb, 0U, 0U, "=IF(B1>0,B1,D1+F1)+Y1*0");
  SetFormula(wb, 0U, 1U, "=A1/2+1");
  SetFormula(wb, 0U, 2U, "=A1+10");
  SetFormula(wb, 0U, 3U, "=C1+1");
  SetFormula(wb, 0U, 4U, "=IF(TRUE,X1,A1)");
  SetFormula(wb, 0U, 5U, "=E1+1");
  SetFormula(wb, 0U, 7U, "=1");
  SetFormula(wb, 0U, 8U, "=H1+1");
  SetFormula(wb, 0U, 9U, "=I1+1");
  RunCycleRecalc(wb, driver);
  EXPECT_TRUE(wb.recalc_engine().unresolved_cycle_cells(0U).empty());
  EXPECT_EQ(CycleMarks(wb), (std::vector<CellNodeId>{{0U, 0U, 0U},
                                                     {0U, 0U, 1U},
                                                     {0U, 0U, 2U},
                                                     {0U, 0U, 3U},
                                                     {0U, 0U, 4U},
                                                     {0U, 0U, 5U},
                                                     {0U, 0U, 23U},
                                                     {0U, 0U, 24U}}));
  EXPECT_NEAR(NumberAt(wb, 0U, 0U), 2.0, 0.01);
  EXPECT_NEAR(NumberAt(wb, 0U, 1U), 2.0, 0.01);
  EXPECT_NEAR(NumberAt(wb, 0U, 2U), 12.0, 0.01);
  EXPECT_NEAR(NumberAt(wb, 0U, 3U), 13.0, 0.01);
  EXPECT_NEAR(NumberAt(wb, 0U, 4U), 6.0, 0.01);
  EXPECT_NEAR(NumberAt(wb, 0U, 5U), 7.0, 0.01);
}

void AssertOffStaticAcyclicComponentReadsAnotherCycle(CycleDriver driver) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 23U, Value::number(4.0))));
  SetFormula(wb, 0U, 0U, "=IF(FALSE,B1,X1)");
  SetFormula(wb, 0U, 1U, "=A1+1");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(NumberAt(wb, 0U, 0U), 4.0);
  EXPECT_EQ(NumberAt(wb, 0U, 1U), 5.0);

  SetFormula(wb, 0U, 23U, "=X1+1");
  RunCycleRecalc(wb, driver);
  EXPECT_EQ(NumberAt(wb, 0U, 0U), 4.0);
  EXPECT_EQ(NumberAt(wb, 0U, 1U), 5.0);
  EXPECT_EQ(NumberAt(wb, 0U, 23U), 0.0);
  EXPECT_EQ(wb.recalc_engine().unresolved_cycle_cells(0U), (std::vector<CellNodeId>{{0U, 0U, 23U}}));
  EXPECT_EQ(CycleMarks(wb), (std::vector<CellNodeId>{{0U, 0U, 0U}, {0U, 0U, 1U}, {0U, 0U, 23U}}));
}

TEST(CycleReaders, OffStaticAcyclicComponentReadsAnotherCycleSerial) {
  AssertOffStaticAcyclicComponentReadsAnotherCycle(CycleDriver::kSerial);
}

TEST(CycleReaders, OffStaticAcyclicComponentReadsAnotherCycleParallel) {
  AssertOffStaticAcyclicComponentReadsAnotherCycle(CycleDriver::kParallel);
}

TEST(CycleReaders, FusedDynamicCycleLeavesReadAcyclicCellUnmarked) {
  Workbook wb = Workbook::create();
  IterativeOptions options;
  options.enabled = true;
  options.max_iterations = 2U;
  wb.set_iterative_options(options);
  SetFormula(wb, 0U, 0U, "=INDIRECT(\"A1\")+1");
  SetFormula(wb, 0U, 25U, "=IF(FALSE,Z1,7+0*NOW())");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(NumberAt(wb, 0U, 25U), 7.0);
  EXPECT_EQ(CycleMarks(wb), (std::vector<CellNodeId>{{0U, 0U, 0U}}));
}

TEST(CycleFreeze, PriorSpillSnapshotAllocationFailureUsesNumError) {
  Workbook wb = Workbook::create();
  SetFormula(wb, 0U, 0U, "=SEQUENCE(2)");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  const SpillRegion* prior = wb.sheet(0U).spill_region_at_anchor(0U, 0U);
  ASSERT_NE(prior, nullptr);
  EXPECT_EQ(prior->rows, 2U);

  DepGraph graph;
  VolatileTracker volatiles;
  DynamicReadLog log(wb, volatiles, graph, 0U);
  log.set_full_capture(true);
  const CellNodeId anchor{0U, 0U, 0U};
  log.capture_prior(anchor, wb.sheet(0U));
  log.restore_frozen(wb, anchor, nullptr, nullptr);

  const Value restored = CellValue(wb, 0U, 0U, 0U);
  ASSERT_TRUE(restored.is_error()) << restored.debug_to_string();
  EXPECT_EQ(restored.as_error(), ErrorCode::Num);
  EXPECT_EQ(wb.sheet(0U).spill_region_at_anchor(0U, 0U), nullptr);
}

TEST(CycleFormulaText, FormulaTextAndItsReaderEvaluate) {
  Workbook wb = Workbook::create();
  SetFormula(wb, 0U, 0U, "=B1+1");
  SetFormula(wb, 0U, 1U, "=A1+1");
  SetFormula(wb, 0U, 2U, "=FORMULATEXT(A1)");
  SetFormula(wb, 0U, 3U, "=LEN(FORMULATEXT(A1))");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  const Value text = CellValue(wb, 0U, 0U, 2U);
  ASSERT_TRUE(text.is_text()) << text.debug_to_string();
  EXPECT_EQ(text.as_text(), "=B1+1");
  EXPECT_EQ(NumberAt(wb, 0U, 3U), 5.0);
  EXPECT_EQ(CycleMarks(wb), (std::vector<CellNodeId>{{0U, 0U, 0U}, {0U, 0U, 1U}}));
}

TEST(CycleObserver, CycleFreeBookObservesNothing) {
  Workbook wb = Workbook::create();
  SetFormula(wb, 0U, 0U, "=1+1");
  SetFormula(wb, 0U, 1U, "=A1+1");
  const auto result = wb.recalc(default_registry());
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  EXPECT_EQ(result.value().observed_cells, 0U);
  EXPECT_EQ(result.value().cells_evaluated, 2U);
}

class SpilledCellRead : public ::testing::TestWithParam<SpillReadDriver> {};

// A1 `=B2*10` reads the second cell of B1's spill, whichever was entered
// first and however the rows are laid out.
TEST_P(SpilledCellRead, ReaderOrdersBehindTheAnchor) {
  for (const bool reader_first : {true, false}) {
    Workbook wb = Workbook::create();
    if (reader_first) {
      SetFormula(wb, 0U, 0U, "=B2*10");
      SetFormula(wb, 0U, 1U, "=SEQUENCE(2)");
    } else {
      SetFormula(wb, 0U, 1U, "=SEQUENCE(2)");
      SetFormula(wb, 0U, 0U, "=B2*10");
    }
    RecalcSpillBook(wb, GetParam());
    EXPECT_EQ(NumberAt(wb, 0U, 0U), 20.0) << (reader_first ? "reader first" : "anchor first");
  }
}

// The reader follows the spill as it changes, shrinks away from the cell,
// grows back over it and disappears.
TEST_P(SpilledCellRead, ReaderFollowsTheSpill) {
  Workbook wb = Workbook::create();
  SetFormula(wb, 0U, 0U, "=B2*10");
  SetFormula(wb, 0U, 1U, "=SEQUENCE(2)");
  RecalcSpillBook(wb, GetParam());
  EXPECT_EQ(NumberAt(wb, 0U, 0U), 20.0);
  SetFormula(wb, 0U, 1U, "=SEQUENCE(2,1,5)");
  RecalcSpillBook(wb, GetParam());
  EXPECT_EQ(NumberAt(wb, 0U, 0U), 60.0) << "changed";
  SetFormula(wb, 0U, 1U, "=SEQUENCE(1)");
  RecalcSpillBook(wb, GetParam());
  EXPECT_EQ(NumberAt(wb, 0U, 0U), 0.0) << "shrunk off B2";
  SetFormula(wb, 0U, 1U, "=SEQUENCE(3)");
  RecalcSpillBook(wb, GetParam());
  EXPECT_EQ(NumberAt(wb, 0U, 0U), 20.0) << "grown back";
  SetFormula(wb, 0U, 1U, "=7");
  RecalcSpillBook(wb, GetParam());
  EXPECT_EQ(NumberAt(wb, 0U, 0U), 0.0) << "no spill";
}

// B1 `=SEQUENCE(2)+D1` with D1 `=B2+100`: D1 reads B1's own spill, so the
// cycle has no prior values.
TEST_P(SpilledCellRead, ReadingTheAnchorsOwnSpillIsCircular) {
  Workbook wb = Workbook::create();
  SetFormula(wb, 0U, 1U, "=SEQUENCE(2)+D1");
  SetFormula(wb, 0U, 3U, "=B2+100");
  RecalcSpillBook(wb, GetParam());
  RecalcSpillBook(wb, GetParam());
  const Value d1 = CellValue(wb, 0U, 0U, 3U);
  ASSERT_TRUE(d1.is_number()) << d1.debug_to_string();
  EXPECT_EQ(d1.as_number(), 0.0);
}

INSTANTIATE_TEST_SUITE_P(Drivers, SpilledCellRead,
                         ::testing::Values(SpillReadDriver::kSerial, SpillReadDriver::kParallel));

// A legacy array block E1:E2 whose formula reads its own anchor is a cycle.
// With no prior value, 0 fills the block, which keeps its formula and write
// protection whichever driver commits it.
class ArrayBlockCycle : public ::testing::TestWithParam<SpillReadDriver> {};

TEST_P(ArrayBlockCycle, CycleValueFillsTheWholeBlock) {
  Workbook wb = Workbook::create();
  SetFormula(wb, 0U, 4U, "=E1+1");
  wb.sheet(0).set_cell_array_block(0U, 4U, 2U, 1U);
  SetFormula(wb, 0U, 6U, "=FORMULATEXT(E2)");
  SetFormula(wb, 1U, 6U, "=ISFORMULA(E2)");
  SetFormula(wb, 2U, 6U, "=E2");
  RecalcSpillBook(wb, GetParam());

  const Sheet& sheet = wb.sheet(0);
  for (std::uint32_t row = 0; row < 2U; ++row) {
    const Value v = sheet.resolve_cell_value(row, 4U);
    ASSERT_TRUE(v.is_number()) << row << " " << v.debug_to_string();
    EXPECT_EQ(v.as_number(), 0.0) << row;
  }
  ASSERT_TRUE(sheet.array_block_covering(1U, 4U).has_value());
  const Value text = CellValue(wb, 0U, 0U, 6U);
  ASSERT_TRUE(text.is_text()) << text.debug_to_string();
  EXPECT_EQ(text.as_text(), "{=E1+1}");
  const Value is_formula = CellValue(wb, 0U, 1U, 6U);
  ASSERT_TRUE(is_formula.is_boolean()) << is_formula.debug_to_string();
  EXPECT_TRUE(is_formula.as_boolean());
  const Value reader = CellValue(wb, 0U, 2U, 6U);
  ASSERT_TRUE(reader.is_number()) << reader.debug_to_string();
  EXPECT_EQ(reader.as_number(), 0.0);

  EXPECT_FALSE(static_cast<bool>(wb.set_cell_value(0U, 1U, 4U, Value::number(5.0))));
  EXPECT_FALSE(static_cast<bool>(wb.set_cell_text(0U, 1U, 4U, "x")));
}

INSTANTIATE_TEST_SUITE_P(Drivers, ArrayBlockCycle,
                         ::testing::Values(SpillReadDriver::kSerial, SpillReadDriver::kParallel));

// A2 `=SEQUENCE(1,3)` and C1 `=SEQUENCE(3)` overlap on C2 with neither
// anchor inside the other's footprint, so no edge orders them. The winner
// must not depend on entry order, on the driver, or on worker timing.
TEST(OverlappingSpillProducers, WinnerIsIndependentOfEntryOrderAndDriver) {
  std::vector<bool> a2_blocked;
  for (int c1_first = 0; c1_first < 2; ++c1_first) {
    for (int run = 0; run < 6; ++run) {
      const SpillReadDriver driver = run == 0 ? SpillReadDriver::kSerial : SpillReadDriver::kParallel;
      Workbook wb = Workbook::create();
      if (c1_first != 0) {
        SetFormula(wb, 0U, 2U, "=SEQUENCE(3)");
        SetFormula(wb, 1U, 0U, "=SEQUENCE(1,3)");
      } else {
        SetFormula(wb, 1U, 0U, "=SEQUENCE(1,3)");
        SetFormula(wb, 0U, 2U, "=SEQUENCE(3)");
      }
      RecalcSpillBook(wb, driver);
      const Value a2 = CellValue(wb, 0U, 1U, 0U);
      const Value c1 = CellValue(wb, 0U, 0U, 2U);
      const bool a2_spill = a2.is_error() && a2.as_error() == ErrorCode::Spill;
      const bool c1_spill = c1.is_error() && c1.as_error() == ErrorCode::Spill;
      EXPECT_NE(a2_spill, c1_spill) << "a2=" << a2.debug_to_string() << " c1=" << c1.debug_to_string();
      a2_blocked.push_back(a2_spill);
    }
  }
  for (const bool blocked : a2_blocked) {
    EXPECT_EQ(blocked, a2_blocked.front());
  }
}

// Inserting a row above the spill re-registers the shifted formulas; the
// index follows, so the moved reader still tracks the moved anchor.
TEST(SpilledCellReadStructural, InsertRowAboveTheSpillKeepsTheLink) {
  Workbook wb = Workbook::create();
  SetFormula(wb, 0U, 0U, "=B2*10");
  SetFormula(wb, 0U, 1U, "=SEQUENCE(2)");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0U, 0U, 1U)));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(NumberAt(wb, 1U, 0U), 20.0);
  SetFormula(wb, 1U, 1U, "=SEQUENCE(2,1,5)");
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  EXPECT_EQ(NumberAt(wb, 1U, 0U), 60.0);
}

// A structural edit that rewrites a formula keeps the cell's cached value;
// the cell is recalculated from that value, not from blank.
class StructuralRewriteKeepsValue : public ::testing::Test {
 protected:
  void Start(CalcMode mode, std::uint32_t max_iterations) {
    wb_.set_calc_mode(mode);
    IterativeOptions options;
    options.enabled = true;
    options.max_iterations = max_iterations;
    wb_.set_iterative_options(options);
  }

  // Enters `text` at `(row, col)`, calculates it, then stores `cached` as the
  // value a loaded book would carry.
  void Seed(std::uint32_t row, std::uint32_t col, const char* text, double cached) {
    SetFormula(wb_, row, col, text);
    ASSERT_TRUE(static_cast<bool>(wb_.recalc(default_registry())));
    wb_.sheet(0).set_cell_cached_value(row, col, Value::number(cached));
  }

  std::string FormulaAt(std::uint32_t row, std::uint32_t col) const {
    const Cell* cell = wb_.sheet(0).cell_at(row, col);
    return cell != nullptr ? cell->formula_text : std::string();
  }

  void Recalc() { ASSERT_TRUE(static_cast<bool>(wb_.recalc(default_registry()))); }

  // Tbl on C1:C2 of the first sheet: header `Col`, one data row.
  void AddTable() {
    ASSERT_TRUE(static_cast<bool>(wb_.set_cell_text(0U, 0U, 2U, "Col")));
    ASSERT_TRUE(static_cast<bool>(wb_.set_cell_value(0U, 1U, 2U, Value::number(1.0))));
    TableMetadata table;
    table.sheet_index = 0U;
    table.name = "Tbl";
    table.display_name = "Tbl";
    table.ref = "C1:C2";
    TableColumn column;
    column.name = "Col";
    table.columns.push_back(std::move(column));
    ASSERT_TRUE(static_cast<bool>(wb_.add_table(std::move(table))));
  }
  void Calculate() { ASSERT_TRUE(static_cast<bool>(wb_.ensure_calculated(default_registry()))); }

  Workbook wb_ = Workbook::create();
};

TEST_F(StructuralRewriteKeepsValue, ManualAccumulatorContinuesAfterRowInsert) {
  Start(CalcMode::kManual, 1U);
  Seed(4U, 0U, "=A5+1", 4.0);
  ASSERT_TRUE(static_cast<bool>(wb_.insert_rows(0U, 0U, 1U)));
  ASSERT_EQ(FormulaAt(5U, 0U), "=A6+1");
  EXPECT_EQ(NumberAt(wb_, 5U, 0U), 4.0);
  Recalc();
  EXPECT_EQ(NumberAt(wb_, 5U, 0U), 5.0);
}

TEST_F(StructuralRewriteKeepsValue, ManualAccumulatorContinuesForEveryIteration) {
  Start(CalcMode::kManual, 5U);
  Seed(4U, 0U, "=A5+1", 16.0);
  ASSERT_TRUE(static_cast<bool>(wb_.insert_rows(0U, 0U, 1U)));
  EXPECT_EQ(NumberAt(wb_, 5U, 0U), 16.0);
  Recalc();
  EXPECT_EQ(NumberAt(wb_, 5U, 0U), 21.0);
}

TEST_F(StructuralRewriteKeepsValue, AutomaticAccumulatorContinuesAfterRowInsert) {
  Start(CalcMode::kAuto, 1U);
  Seed(4U, 0U, "=A5+1", 4.0);
  ASSERT_TRUE(static_cast<bool>(wb_.insert_rows(0U, 0U, 1U)));
  Calculate();
  EXPECT_EQ(NumberAt(wb_, 5U, 0U), 5.0);
}

TEST_F(StructuralRewriteKeepsValue, AutomaticAccumulatorContinuesForEveryIteration) {
  Start(CalcMode::kAuto, 5U);
  Seed(4U, 0U, "=A5+1", 20.0);
  ASSERT_TRUE(static_cast<bool>(wb_.insert_rows(0U, 0U, 1U)));
  Calculate();
  EXPECT_EQ(NumberAt(wb_, 5U, 0U), 25.0);
}

TEST_F(StructuralRewriteKeepsValue, TwoCellCycleContinuesAfterRowInsert) {
  Start(CalcMode::kManual, 1U);
  SetFormula(wb_, 4U, 0U, "=B5+1");
  SetFormula(wb_, 4U, 1U, "=A5+1");
  Recalc();
  wb_.sheet(0).set_cell_cached_value(4U, 0U, Value::number(7.0));
  wb_.sheet(0).set_cell_cached_value(4U, 1U, Value::number(8.0));
  ASSERT_TRUE(static_cast<bool>(wb_.insert_rows(0U, 0U, 1U)));
  EXPECT_EQ(NumberAt(wb_, 5U, 0U), 7.0);
  EXPECT_EQ(NumberAt(wb_, 5U, 1U), 8.0);
  Recalc();
  EXPECT_EQ(NumberAt(wb_, 5U, 0U), 9.0);
  EXPECT_EQ(NumberAt(wb_, 5U, 1U), 10.0);
}

TEST_F(StructuralRewriteKeepsValue, AccumulatorContinuesAfterColumnInsert) {
  Start(CalcMode::kManual, 1U);
  Seed(4U, 0U, "=A5+1", 4.0);
  ASSERT_TRUE(static_cast<bool>(wb_.insert_cols(0U, 0U, 1U)));
  ASSERT_EQ(FormulaAt(4U, 1U), "=B5+1");
  EXPECT_EQ(NumberAt(wb_, 4U, 1U), 4.0);
  Recalc();
  EXPECT_EQ(NumberAt(wb_, 4U, 1U), 5.0);
}

TEST_F(StructuralRewriteKeepsValue, AccumulatorContinuesAfterRowDelete) {
  Start(CalcMode::kManual, 1U);
  Seed(4U, 0U, "=A5+1", 4.0);
  ASSERT_TRUE(static_cast<bool>(wb_.delete_rows(0U, 0U, 1U)));
  ASSERT_EQ(FormulaAt(3U, 0U), "=A4+1");
  EXPECT_EQ(NumberAt(wb_, 3U, 0U), 4.0);
  Recalc();
  EXPECT_EQ(NumberAt(wb_, 3U, 0U), 5.0);
}

TEST_F(StructuralRewriteKeepsValue, UnmovedCellWithRewrittenTextContinues) {
  Start(CalcMode::kManual, 1U);
  Seed(0U, 0U, "=A1+1+0*A5", 4.0);
  ASSERT_TRUE(static_cast<bool>(wb_.insert_rows(0U, 2U, 1U)));
  ASSERT_EQ(FormulaAt(0U, 0U), "=A1+1+0*A6");
  EXPECT_EQ(NumberAt(wb_, 0U, 0U), 4.0);
  Recalc();
  EXPECT_EQ(NumberAt(wb_, 0U, 0U), 5.0);
}

TEST_F(StructuralRewriteKeepsValue, UnchangedTextKeepsItsValue) {
  Start(CalcMode::kManual, 1U);
  Seed(0U, 0U, "=A1+1", 4.0);
  ASSERT_TRUE(static_cast<bool>(wb_.insert_rows(0U, 2U, 1U)));
  ASSERT_EQ(FormulaAt(0U, 0U), "=A1+1");
  EXPECT_EQ(NumberAt(wb_, 0U, 0U), 4.0);
}

TEST_F(StructuralRewriteKeepsValue, ManualNonCyclicFormulaKeepsItsValue) {
  Start(CalcMode::kManual, 1U);
  ASSERT_TRUE(static_cast<bool>(wb_.set_cell_value(0U, 4U, 0U, Value::number(2.0))));
  Seed(4U, 1U, "=A5*10", 20.0);
  ASSERT_TRUE(static_cast<bool>(wb_.insert_rows(0U, 0U, 1U)));
  ASSERT_EQ(FormulaAt(5U, 1U), "=A6*10");
  EXPECT_EQ(NumberAt(wb_, 5U, 1U), 20.0);
  Recalc();
  EXPECT_EQ(NumberAt(wb_, 5U, 1U), 20.0);
}

TEST_F(StructuralRewriteKeepsValue, AccumulatorContinuesAfterSheetRename) {
  Start(CalcMode::kManual, 1U);
  const std::size_t other = wb_.add_sheet("Other");
  Seed(0U, 0U, "=A1+Other!B1*0+1", 4.0);
  ASSERT_TRUE(static_cast<bool>(wb_.rename_sheet(static_cast<std::uint32_t>(other), "Renamed")));
  ASSERT_EQ(FormulaAt(0U, 0U), "=A1+Renamed!B1*0+1");
  EXPECT_EQ(NumberAt(wb_, 0U, 0U), 4.0);
  Recalc();
  EXPECT_EQ(NumberAt(wb_, 0U, 0U), 5.0);
}

TEST_F(StructuralRewriteKeepsValue, AccumulatorContinuesAfterTableRename) {
  Start(CalcMode::kManual, 1U);
  AddTable();
  Seed(0U, 0U, "=A1+SUM(Tbl[Col])*0+1", 4.0);
  ASSERT_TRUE(static_cast<bool>(wb_.rename_table(0U, "Renamed", "Renamed")));
  ASSERT_NE(FormulaAt(0U, 0U).find("Renamed[Col]"), std::string::npos) << FormulaAt(0U, 0U);
  EXPECT_EQ(NumberAt(wb_, 0U, 0U), 4.0);
  Recalc();
  EXPECT_EQ(NumberAt(wb_, 0U, 0U), 5.0);
}

TEST_F(StructuralRewriteKeepsValue, AccumulatorContinuesAfterTableColumnRename) {
  Start(CalcMode::kManual, 1U);
  AddTable();
  Seed(0U, 0U, "=A1+SUM(Tbl[Col])*0+1", 4.0);
  ASSERT_TRUE(static_cast<bool>(wb_.rename_table_column(0U, 0U, "Qty")));
  ASSERT_NE(FormulaAt(0U, 0U).find("Tbl[Qty]"), std::string::npos) << FormulaAt(0U, 0U);
  EXPECT_EQ(NumberAt(wb_, 0U, 0U), 4.0);
  Recalc();
  EXPECT_EQ(NumberAt(wb_, 0U, 0U), 5.0);
}

TEST_F(StructuralRewriteKeepsValue, SheetDeleteKeepsTheValueUntilRecalc) {
  Start(CalcMode::kManual, 1U);
  const std::size_t other = wb_.add_sheet("Other");
  Seed(0U, 0U, "=A1+Other!B1*0+1", 4.0);
  ASSERT_TRUE(static_cast<bool>(wb_.remove_sheet(static_cast<std::uint32_t>(other))));
  ASSERT_EQ(FormulaAt(0U, 0U), "=A1+#REF!B1*0+1");
  EXPECT_EQ(NumberAt(wb_, 0U, 0U), 4.0);
  Recalc();
  const Value after = CellValue(wb_, 0U, 0U, 0U);
  ASSERT_TRUE(after.is_error()) << after.debug_to_string();
  EXPECT_EQ(after.as_error(), ErrorCode::Ref);
}

TEST_F(StructuralRewriteKeepsValue, SheetMoveOutOfASpanKeepsTheValueUntilRecalc) {
  Start(CalcMode::kManual, 1U);
  const double inputs[] = {3.0, 5.0, 7.0};
  const char* const names[] = {"First", "Mid", "Last"};
  for (std::size_t i = 0; i < 3U; ++i) {
    const std::size_t index = wb_.add_sheet(names[i]);
    ASSERT_TRUE(static_cast<bool>(wb_.set_cell_value(index, 0U, 1U, Value::number(inputs[i]))));
  }
  SetFormula(wb_, 0U, 0U, "=SUM(First:Last!B1)");
  Recalc();
  ASSERT_EQ(NumberAt(wb_, 0U, 0U), 15.0);
  ASSERT_TRUE(static_cast<bool>(wb_.move_sheet(2U, 3U)));
  ASSERT_EQ(FormulaAt(0U, 0U), "=SUM(First:Last!B1)");
  EXPECT_EQ(NumberAt(wb_, 0U, 0U), 15.0);
  Recalc();
  EXPECT_EQ(NumberAt(wb_, 0U, 0U), 10.0);
}

TEST_F(StructuralRewriteKeepsValue, ManualMovedAccumulatorContinues) {
  Start(CalcMode::kManual, 1U);
  Seed(4U, 3U, "=D5+1", 4.0);
  ASSERT_TRUE(static_cast<bool>(wb_.move_cells(0U, MergeRange{4U, 3U, 4U, 3U}, 8U, 5U)));
  ASSERT_EQ(FormulaAt(8U, 5U), "=F9+1");
  EXPECT_EQ(wb_.sheet(0).cell_at(4U, 3U), nullptr);
  EXPECT_EQ(NumberAt(wb_, 8U, 5U), 4.0);
  Recalc();
  EXPECT_EQ(NumberAt(wb_, 8U, 5U), 5.0);
}

TEST_F(StructuralRewriteKeepsValue, AutomaticMovedAccumulatorContinues) {
  Start(CalcMode::kAuto, 1U);
  Seed(4U, 3U, "=D5+1", 4.0);
  ASSERT_TRUE(static_cast<bool>(wb_.move_cells(0U, MergeRange{4U, 3U, 4U, 3U}, 8U, 5U)));
  Calculate();
  EXPECT_EQ(NumberAt(wb_, 8U, 5U), 5.0);
}

TEST_F(StructuralRewriteKeepsValue, MovedStaleFormulaKeepsItsValueUntilRecalc) {
  Start(CalcMode::kManual, 1U);
  ASSERT_TRUE(static_cast<bool>(wb_.set_cell_value(0U, 4U, 3U, Value::number(1.0))));
  SetFormula(wb_, 4U, 4U, "=D5*10");
  Recalc();
  ASSERT_TRUE(static_cast<bool>(wb_.set_cell_value(0U, 4U, 3U, Value::number(2.0))));
  ASSERT_EQ(NumberAt(wb_, 4U, 4U), 10.0);
  ASSERT_TRUE(static_cast<bool>(wb_.move_cells(0U, MergeRange{4U, 3U, 4U, 4U}, 8U, 5U)));
  ASSERT_EQ(FormulaAt(8U, 6U), "=F9*10");
  EXPECT_EQ(NumberAt(wb_, 8U, 6U), 10.0);
  Recalc();
  EXPECT_EQ(NumberAt(wb_, 8U, 6U), 20.0);
}

TEST_F(StructuralRewriteKeepsValue, MovedFormulaKeepsItsCachedText) {
  Start(CalcMode::kManual, 1U);
  ASSERT_TRUE(static_cast<bool>(wb_.set_cell_text(0U, 4U, 3U, "ab")));
  SetFormula(wb_, 4U, 4U, "=D5&\"!\"");
  Recalc();
  ASSERT_TRUE(static_cast<bool>(wb_.set_cell_text(0U, 4U, 3U, "cd")));
  ASSERT_TRUE(static_cast<bool>(wb_.move_cells(0U, MergeRange{4U, 3U, 4U, 4U}, 8U, 5U)));
  const Value before = CellValue(wb_, 0U, 8U, 6U);
  ASSERT_TRUE(before.is_text()) << before.debug_to_string();
  EXPECT_EQ(before.as_text(), "ab!");
  Recalc();
  const Value after = CellValue(wb_, 0U, 8U, 6U);
  ASSERT_TRUE(after.is_text()) << after.debug_to_string();
  EXPECT_EQ(after.as_text(), "cd!");
}

TEST_F(StructuralRewriteKeepsValue, MovedFormulaKeepsItsErrorDetailAndRichValue) {
  Start(CalcMode::kManual, 1U);
  SetFormula(wb_, 4U, 3U, "=1+0");
  SetFormula(wb_, 4U, 4U, "=2+0");
  Recalc();
  Sheet& sheet = wb_.sheet(0);
  sheet.set_cell_cached_value(4U, 3U, Value::error(ErrorCode::Calc));
  CellErrorDetail detail;
  detail.code = ErrorCode::Calc;
  detail.sub_type = 3U;
  sheet.set_error_detail(4U, 3U, detail);
  sheet.set_cell_cached_value(4U, 4U, Value::error(ErrorCode::Value));
  OpaqueRichValue rich;
  rich.structure_type = "_error";
  sheet.set_rich_value(4U, 4U, rich);
  ASSERT_TRUE(static_cast<bool>(wb_.move_cells(0U, MergeRange{4U, 3U, 4U, 4U}, 8U, 5U)));

  const Value calc = CellValue(wb_, 0U, 8U, 5U);
  ASSERT_TRUE(calc.is_error()) << calc.debug_to_string();
  EXPECT_EQ(calc.as_error(), ErrorCode::Calc);
  const std::optional<CellErrorDetail> moved_detail = sheet.error_detail_at(8U, 5U);
  ASSERT_TRUE(moved_detail.has_value());
  EXPECT_EQ(moved_detail->code, ErrorCode::Calc);
  EXPECT_EQ(moved_detail->sub_type, 3U);
  EXPECT_FALSE(sheet.error_detail_at(4U, 3U).has_value());

  const Value value = CellValue(wb_, 0U, 8U, 6U);
  ASSERT_TRUE(value.is_error()) << value.debug_to_string();
  EXPECT_EQ(value.as_error(), ErrorCode::Value);
  const std::optional<OpaqueRichValue> moved_rich = sheet.rich_value_at(8U, 6U);
  ASSERT_TRUE(moved_rich.has_value());
  EXPECT_EQ(moved_rich->structure_type, "_error");
  EXPECT_FALSE(sheet.rich_value_at(4U, 4U).has_value());
}

TEST(EditClosure, FormulaWriteClosureClassifiesSelfAndRectangles) {
  Workbook wb = Workbook::create();
  EXPECT_EQ(wb.formula_write_closure(0U, 0U, 0U, 0U, 0U, "=A1+1"), EditClosure::kMay);
  EXPECT_EQ(wb.formula_write_closure(0U, 0U, 0U, 0U, 1U, "=SUM(A1:B1)"), EditClosure::kMay);

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 2U, "=A2+1")));
  EXPECT_EQ(wb.formula_write_closure(0U, 0U, 0U, 1U, 0U, "=C1"), EditClosure::kMay);
}

TEST(EditClosure, FormulaWriteClosureFindsCyclesAlongChains) {
  for (const bool reverse : {false, true}) {
    SCOPED_TRACE(reverse ? "bottom-up" : "top-down");
    Workbook wb = Workbook::create();
    for (std::uint32_t step = 0U; step < 3U; ++step) {
      const std::uint32_t row = reverse ? 2U - step : step;
      const std::string formula = "=A" + std::to_string(row + 2U);
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row, 0U, formula)));
    }
    EXPECT_EQ(wb.formula_write_closure(0U, 3U, 0U, 3U, 0U, "=A1"), EditClosure::kMay);
    EXPECT_EQ(wb.formula_write_closure(0U, 2U, 0U, 2U, 0U, "=A1"), EditClosure::kMay);
    // An interior member with both a dependent and a precedent formula.
    EXPECT_EQ(wb.formula_write_closure(0U, 1U, 0U, 1U, 0U, "=A3+A1"), EditClosure::kMay);
    EXPECT_EQ(wb.formula_write_closure(0U, 1U, 0U, 1U, 0U, "=A3+1"), EditClosure::kCannot);
  }
}

TEST(EditClosure, FormulaWriteClosureFindsNameAndThreeDimensionalCycles) {
  {
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("NamedCell", "Sheet1!$A$1")));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=NamedCell")));
    EXPECT_EQ(wb.formula_write_closure(0U, 0U, 0U, 0U, 0U, "=B1"), EditClosure::kMay);
  }

  {
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.rename_sheet(0U, "First")));
    const std::size_t middle = wb.add_sheet("Middle");
    const std::size_t last = wb.add_sheet("Last");
    const std::size_t calc = wb.add_sheet("Calc");
    ASSERT_EQ(middle, 1U);
    ASSERT_EQ(last, 2U);
    ASSERT_EQ(calc, 3U);
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(calc, 0U, 1U, "=SUM(First:Last!A1)")));
    EXPECT_EQ(wb.formula_write_closure(middle, 0U, 0U, 0U, 0U, "=Calc!B1"), EditClosure::kMay);
  }
}

TEST(EditClosure, FormulaWriteClosureFindsWholeColumnAndRangeNodeCycles) {
  {
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=SUM(A:A)")));
    EXPECT_EQ(wb.formula_write_closure(0U, 0U, 0U, 0U, 0U, "=B1"), EditClosure::kMay);
  }

  {
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=SUM(A1:A60000)")));
    EXPECT_EQ(wb.formula_write_closure(0U, 50000U, 0U, 50000U, 0U, "=B1"), EditClosure::kMay);
  }

  {
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 2U, "=SUM(A2:A60000)")));
    EXPECT_EQ(wb.formula_write_closure(0U, 0U, 0U, 1U, 0U, "=C1"), EditClosure::kMay);
  }
}

TEST(EditClosure, FormulaWriteClosureFollowsACommittedSpill) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=SEQUENCE(2)+B1")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  ASSERT_NE(wb.sheet(0U).spill_region_at_anchor(0U, 0U), nullptr);
  EXPECT_EQ(wb.formula_write_closure(0U, 0U, 1U, 0U, 1U, "=A2"), EditClosure::kMay);
}

TEST(EditClosure, FormulaWriteClosureRejectsUnconnectedAndDynamicOnlyFormulas) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 3U, "=1+1")));
  EXPECT_EQ(wb.formula_write_closure(0U, 0U, 1U, 0U, 1U, "=C1+1"), EditClosure::kCannot);
  EXPECT_EQ(wb.formula_write_closure(0U, 0U, 1U, 0U, 1U, "=INDIRECT(\"B1\")"), EditClosure::kCannot);
}

TEST(EditClosure, ResolveClosureCandidatesFindsOneNewCandidate) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=B1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=A1+1")));
  EXPECT_TRUE(wb.recalc_engine().resolve_closure_candidates());
}

// A batch of candidates forming a long chain is checked in linear visits, and a cycle registered after the chain
// members have been cleared is still found.
TEST(EditClosure, ResolveClosureCandidatesSkipsClearedChain) {
  constexpr std::uint32_t kChain = 400U;
  for (const bool cyclic : {false, true}) {
    SCOPED_TRACE(cyclic ? "cyclic" : "acyclic");
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 0U, Value::number(1.0))));
    for (std::uint32_t row = 1U; row < kChain; ++row) {
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row, 0U, "=A" + std::to_string(row) + "+1")));
    }
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 500U, 0U, "=A502+A" + std::to_string(kChain))));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 501U, 0U, cyclic ? "=A501" : "=A400")));
    const std::uint64_t before = wb.edit_calc_counters().closure_visits;
    EXPECT_EQ(wb.recalc_engine().resolve_closure_candidates(), cyclic);
    EXPECT_LE(wb.edit_calc_counters().closure_visits - before, 8U * kChain);
  }
}

constexpr std::uint64_t kOverflowFormulas = 1025U;

// Registers more acyclic graph nodes on the first sheet than the candidate set holds.
void OverflowClosureCandidates(Workbook& wb) {
  for (std::uint32_t row = 10U; row < 10U + kOverflowFormulas; ++row) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row, 0U, "=C1")));
  }
}

TEST(EditClosure, ResolveClosureCandidatesHandlesOverflow) {
  for (const bool cyclic : {false, true}) {
    SCOPED_TRACE(cyclic ? "cyclic" : "acyclic");
    Workbook wb = Workbook::create();
    OverflowClosureCandidates(wb);
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=B1+1")));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, cyclic ? "=A1+1" : "=D1+1")));
    const std::uint64_t before = wb.edit_calc_counters().closure_visits;
    EXPECT_EQ(wb.recalc_engine().resolve_closure_candidates(), cyclic);
    // The whole-graph search visits every node; a per-candidate search would stop at A1.
    EXPECT_GE(wb.edit_calc_counters().closure_visits - before, kOverflowFormulas);
  }
}

void AddThreeDimensionalSpanReader(Workbook& wb, bool overflow_candidates, bool close_cycle) {
  ASSERT_TRUE(static_cast<bool>(wb.rename_sheet(0U, "First")));
  const std::size_t middle = wb.add_sheet("Middle");
  wb.add_sheet("Last");
  const std::size_t calc = wb.add_sheet("Calc");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(calc, 0U, 1U, "=SUM(First:Last!A1)")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  if (overflow_candidates) {
    OverflowClosureCandidates(wb);
  }
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(middle, 0U, 0U, close_cycle ? "=Calc!B1" : "=Calc!C1")));
}

TEST(EditClosure, ResolveClosureCandidatesFindsThreeDimensionalCycleBeforeOverflow) {
  Workbook wb = Workbook::create();
  AddThreeDimensionalSpanReader(wb, false, true);
  EXPECT_TRUE(wb.recalc_engine().resolve_closure_candidates());
}

TEST(EditClosure, ResolveClosureCandidatesAfterOverflowFindsOnlyCyclesThroughThreeDimensionalSpans) {
  for (const bool cyclic : {false, true}) {
    SCOPED_TRACE(cyclic ? "cyclic" : "acyclic");
    Workbook wb = Workbook::create();
    AddThreeDimensionalSpanReader(wb, true, cyclic);
    EXPECT_EQ(wb.recalc_engine().resolve_closure_candidates(), cyclic);
  }
}

TEST(EditClosure, ResolveClosureCandidatesSkipsSearchWhenCycleStateExists) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=B1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=A1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  ASSERT_FALSE(wb.recalc_engine().unresolved_cycle_cells(0U).empty());
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 3U, "=1")));
  EXPECT_FALSE(wb.recalc_engine().resolve_closure_candidates());
}

void AssertChainClosureVisitsBounded(bool reverse) {
  constexpr std::uint32_t kFormulaCount = 10000U;
  Workbook wb = Workbook::create();
  std::uint64_t max_visits = 0U;
  std::uint32_t max_row = 0U;
  for (std::uint32_t step = 0U; step < kFormulaCount; ++step) {
    const std::uint32_t row = reverse ? kFormulaCount - step - 1U : step;
    const std::string formula = "=A" + std::to_string(row + 2U) + "+1";
    const std::uint64_t before = wb.edit_calc_counters().closure_visits;
    EXPECT_EQ(wb.formula_write_closure(0U, row, 0U, row, 0U, formula), EditClosure::kCannot);
    ASSERT_TRUE(static_cast<bool>(wb.begin_counted_edit(default_registry(), EditSettle::kNever)));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row, 0U, formula)));
    ASSERT_TRUE(static_cast<bool>(wb.finish_counted_edit(default_registry(), EditPasses{1U, false}, true)));
    const std::uint64_t visits = wb.edit_calc_counters().closure_visits - before;
    if (visits > max_visits) {
      max_visits = visits;
      max_row = row;
    }
  }
  EXPECT_LE(max_visits, 8U) << "row " << max_row;
  EXPECT_EQ(wb.edit_calc_counters().passes, 0U);
  EXPECT_EQ(wb.edit_calc_counters().settles, 0U);
}

TEST(EditClosure, ClosureVisitsStayBoundedForLongChains) {
  AssertChainClosureVisitsBounded(false);
  AssertChainClosureVisitsBounded(true);
}

TEST(EditClosure, ShortPrecedentWalkBoundsWideDependentWalk) {
  Workbook wb = Workbook::create();
  for (std::uint32_t row = 1U; row <= 256U; ++row) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row, 0U, "=A$1+1")));
  }
  const auto before = wb.edit_calc_counters().closure_visits;
  EXPECT_EQ(wb.formula_write_closure(0U, 0U, 0U, 0U, 0U, "=B1"), EditClosure::kCannot);
  EXPECT_LE(wb.edit_calc_counters().closure_visits - before, 5U);
}

TEST(EditClosure, BandEditsCanCloseCycles) {
  {
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=SUM(A2:B2)")));
    ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
    ASSERT_FALSE(wb.counts_edits());
    ASSERT_TRUE(static_cast<bool>(wb.insert_cells(0U, MergeRange{0U, 0U, 0U, 0U}, CellShift::kDown)));
    EXPECT_TRUE(wb.counts_edits());
  }

  {
    Workbook wb = Workbook::create();
    // A1:B2 crosses the band and outlives the deleted row, so it stays put while A3 moves into it.
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 2U, 0U, "=SUM(A1:B2)")));
    ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
    ASSERT_FALSE(wb.counts_edits());
    ASSERT_TRUE(static_cast<bool>(wb.delete_cells(0U, MergeRange{0U, 0U, 0U, 0U}, CellShift::kUp)));
    EXPECT_TRUE(wb.counts_edits());
  }
}

TableMetadata MakeEditClosureTable(std::string name, std::string ref, bool totals_row = false) {
  TableMetadata table;
  table.name = name;
  table.display_name = std::move(name);
  table.ref = std::move(ref);
  table.totals_row = totals_row;
  table.columns.emplace_back(1U, "Col", "", totals_row ? "sum" : "", "");
  return table;
}

TEST(EditClosure, TableRangeChangesCanCloseCycles) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_text(0U, 0U, 0U, "Col")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 2U, 0U, "=SUM(T[Col])")));
  auto table = wb.add_table(MakeEditClosureTable("T", "A1:A2"));
  ASSERT_TRUE(static_cast<bool>(table));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  ASSERT_FALSE(wb.counts_edits());

  ASSERT_TRUE(static_cast<bool>(wb.resize_table(table.value(), MergeRange{0U, 0U, 2U, 0U})));
  EXPECT_TRUE(wb.counts_edits());
}

TEST(EditClosure, TableFormulaPatchesCanCloseCycles) {
  {
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_text(0U, 0U, 1U, "Col")));
    auto table = wb.add_table(MakeEditClosureTable("T", "B1:B3", true));
    ASSERT_TRUE(static_cast<bool>(table));
    ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
    ASSERT_FALSE(wb.counts_edits());

    TableColumn& column = wb.mutable_tables()[table.value()].columns[0U];
    column.totals_function = "custom";
    column.totals_row_formula = "B3+1";
    ASSERT_TRUE(static_cast<bool>(wb.write_table_totals_cell(table.value(), 0U)));
    EXPECT_TRUE(wb.counts_edits());
  }

  {
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_text(0U, 0U, 1U, "Col")));
    auto table = wb.add_table(MakeEditClosureTable("T", "B1:B3"));
    ASSERT_TRUE(static_cast<bool>(table));
    ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
    ASSERT_FALSE(wb.counts_edits());

    ASSERT_TRUE(static_cast<bool>(wb.set_table_calculated_column(0U, table.value(), 0U, "=B2+1")));
    EXPECT_TRUE(wb.counts_edits());
  }
}

TEST(EditClosure, AddingAndRenamingTablesCanCloseCycles) {
  {
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_text(0U, 0U, 1U, "Col")));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 1U, "=SUM(Later[Col])")));
    ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
    ASSERT_FALSE(wb.counts_edits());

    ASSERT_TRUE(static_cast<bool>(wb.add_table(MakeEditClosureTable("Later", "B1:B2"))));
    EXPECT_TRUE(wb.counts_edits());
  }

  {
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_text(0U, 0U, 1U, "Col")));
    auto table = wb.add_table(MakeEditClosureTable("Earlier", "B1:B2"));
    ASSERT_TRUE(static_cast<bool>(table));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 1U, 1U, "=SUM(Later[Col])")));
    ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
    ASSERT_FALSE(wb.counts_edits());

    ASSERT_TRUE(static_cast<bool>(wb.rename_table(table.value(), "Later", "Later")));
    EXPECT_TRUE(wb.counts_edits());
  }
}

TEST(EditClosure, RenamingSheetCanCloseCycles) {
  Workbook wb = Workbook::create();
  const std::size_t other = wb.add_sheet("Other");
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=Future!A1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(other, 0U, 0U, "=Sheet1!A1+1")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  ASSERT_FALSE(wb.counts_edits());

  ASSERT_TRUE(static_cast<bool>(wb.rename_sheet(static_cast<std::uint32_t>(other), "Future")));
  EXPECT_TRUE(wb.counts_edits());
}

TEST(EditClosure, BuiltInNameChangesCanCloseCycles) {
  {
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=SUM(_xlnm.Print_Area)")));
    ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
    ASSERT_FALSE(wb.counts_edits());

    ASSERT_TRUE(static_cast<bool>(wb.set_defined_name_scoped("_xlnm.Print_Area", "Sheet1!$A$1", 0)));
    EXPECT_TRUE(wb.counts_edits());
  }

  {
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=SUM(_xlnm._FilterDatabase)")));
    ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
    ASSERT_FALSE(wb.counts_edits());
    AutoFilter filter;
    filter.range = MergeRange{0U, 0U, 0U, 0U};

    ASSERT_TRUE(static_cast<bool>(wb.set_sheet_auto_filter(0U, std::move(filter))));
    EXPECT_TRUE(wb.counts_edits());
  }
}

TEST(EditClosure, RemovingScopedNameCanCloseCycles) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("N", "$B$1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name_scoped("N", "$D$1", 0)));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=N")));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  ASSERT_FALSE(wb.counts_edits());

  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name_scoped("N", "", 0)));
  EXPECT_TRUE(wb.counts_edits());
}

TEST(RecalcEngine, FrozenCycleMembersSitOutALaterWave) {
  // A1:B1 is a volatile cycle that never settles, so with iteration off its members are frozen for the rest of the
  // pass. C1 reads D1 through INDIRECT before D1 commits, which forces a second wave; volatility seeds A1 again there,
  // but frozen members are pruned from the wave. One engine pass, so the edit settle of Workbook::recalc is not
  // counted.
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 0U, "=B1+1+RAND()*0")));     // A1
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=A1")));                // B1
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 2U, "=INDIRECT(\"D1\")")));  // C1
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 3U, "=2+3")));               // D1
  auto stats = wb.recalc_engine().recalc(wb, default_registry(), CyclePass::kSkip);
  ASSERT_TRUE(static_cast<bool>(stats));
  EXPECT_EQ(stats.value().cycle_cells, 2U);
  EXPECT_EQ(stats.value().cells_evaluated, 3U) << "D1, then C1 before and after it learns the D1 edge";
  const Value c1 = CellValue(wb, 0U, 0U, 2U);
  ASSERT_TRUE(c1.is_number());
  EXPECT_EQ(c1.as_number(), 5.0);
}

// One formula per (sheet, row, col) cell, entered in order.
struct FormulaAt {
  std::size_t sheet;
  std::uint32_t row;
  std::uint32_t col;
  const char* text;
};

Workbook WorkbookWith(const std::vector<FormulaAt>& formulas) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");
  for (const FormulaAt& formula : formulas) {
    EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(formula.sheet, formula.row, formula.col, formula.text)))
        << formula.text;
  }
  return wb;
}

// Registers each cell of `after` into `before`'s engine, as a structural edit's caller does once the sheet has
// moved, then finishes the edit against `after`.
void RegisterAgainAndFinish(Workbook& before, const Workbook& after, const std::vector<CellNodeId>& cells) {
  for (const CellNodeId cell : cells) {
    const Cell* formula = after.sheet(cell.sheet_id).cell_at(cell.row, cell.col);
    ASSERT_NE(formula, nullptr);
    ASSERT_NE(formula->tree, nullptr);
    before.recalc_engine().register_formula(cell, formula->tree->root(), after);
  }
  before.recalc_engine().finish_structural_edit(after);
}

// Unregistering a formula removes its node and the readers' edges into it, so their reference counts go too.
TEST(StructuralRekey, UnregisteringAReadFormulaDropsItsReadersReferences) {
  Workbook wb = WorkbookWith({{0U, 1U, 1U, "=7*1"}, {0U, 0U, 4U, "=B2+1"}});
  wb.recalc_engine().unregister_formula(CellNodeId{0U, 1U, 1U});
  wb.recalc_engine().unregister_formula(CellNodeId{0U, 0U, 4U});
  const std::string digest = wb.recalc_engine().structural_digest_for_testing();
  EXPECT_EQ(digest.find("referenced 0:1:1"), std::string::npos) << digest;
}

// A formula that fails to parse leaves its cell in place, so the formulas reading the cell keep their edge to it
// and follow whatever the cell holds next.
TEST(RecalcEngineEdits, ReadersOfAnUnparseableFormulaFollowTheCellsNextContent) {
  for (const bool next_is_formula : {false, true}) {
    SCOPED_TRACE(next_is_formula ? "next is a formula" : "next is a value");
    Workbook wb = Workbook::create();
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=1")));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 2U, "=B1*2")));
    ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=1+")));
    ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
    EXPECT_EQ(CellValue(wb, 0U, 0U, 2U), Value::error(ErrorCode::Name));
    const std::string digest = wb.recalc_engine().structural_digest_for_testing();
    EXPECT_NE(digest.find("edge 0:0:2 -> 0:0:1 authored"), std::string::npos) << digest;

    if (next_is_formula) {
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 1U, "=5")));
    } else {
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 1U, Value::number(5.0))));
    }
    ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
    EXPECT_EQ(CellValue(wb, 0U, 0U, 2U), Value::number(10.0));
  }
}

TEST(StructuralRekey, InsertRowsMovesFormulasInPlace) {
  Workbook before = WorkbookWith({{0U, 4U, 1U, "=A5+A1"},
                                  {0U, 19U, 2U, "=SUM(A10:A12)"},
                                  {0U, 0U, 3U, "=SUM(A:A)"},
                                  {0U, 7U, 4U, "=RAND()+B5"},
                                  {0U, 5U, 0U, "=1+1"},
                                  {1U, 0U, 0U, "=Sheet1!B5*2"}});
  Workbook after = WorkbookWith({{0U, 6U, 1U, "=A7+A1"},
                                 {0U, 21U, 2U, "=SUM(A12:A14)"},
                                 {0U, 0U, 3U, "=SUM(A:A)"},
                                 {0U, 9U, 4U, "=RAND()+B7"},
                                 {0U, 7U, 0U, "=1+1"},
                                 {1U, 0U, 0U, "=Sheet1!B7*2"}});
  StructuralEdit edit;
  edit.index = 3U;
  edit.count = 2U;
  edit.row_axis = true;

  EXPECT_TRUE(before.recalc_engine().rekey_for_structural_edit(0U, edit, {}, {CellNodeId{1U, 0U, 0U}}).empty());
  RegisterAgainAndFinish(before, after, {});
  EXPECT_EQ(before.recalc_engine().structural_digest_for_testing(),
            after.recalc_engine().structural_digest_for_testing());
}

TEST(StructuralRekey, DeleteRowsRegistersAgainTheFormulasThatLostAReference) {
  Workbook before = WorkbookWith({{0U, 1U, 1U, "=7*1"},
                                  {0U, 9U, 1U, "=A3"},
                                  {0U, 19U, 2U, "=A15*2"},
                                  {0U, 0U, 3U, "=SUM(A5:A8)"},
                                  {0U, 0U, 4U, "=B2+1"}});
  Workbook after = WorkbookWith(
      {{0U, 7U, 1U, "=#REF!"}, {0U, 17U, 2U, "=A13*2"}, {0U, 0U, 3U, "=SUM(A3:A6)"}, {0U, 0U, 4U, "=#REF!+1"}});
  StructuralEdit edit;
  edit.index = 1U;
  edit.count = 2U;
  edit.is_delete = true;
  edit.row_axis = true;

  before.recalc_engine().unregister_formula(CellNodeId{0U, 1U, 1U});
  const std::vector<CellNodeId> again = before.recalc_engine().rekey_for_structural_edit(
      0U, edit, {CellNodeId{0U, 9U, 1U}, CellNodeId{0U, 0U, 4U}}, {CellNodeId{0U, 0U, 3U}});
  EXPECT_EQ(again, (std::vector<CellNodeId>{CellNodeId{0U, 0U, 4U}, CellNodeId{0U, 7U, 1U}}));
  RegisterAgainAndFinish(before, after, again);
  EXPECT_EQ(before.recalc_engine().structural_digest_for_testing(),
            after.recalc_engine().structural_digest_for_testing());
}

TEST(StructuralRekey, BandDeleteRegistersAgainAReaderOfASmallCrossingRectangle) {
  // C32 moves to C29, inside E1's rectangle, which keeps its extent because it crosses the band. The rectangle
  // is small enough to be stored as per-cell edges, which the cell rule would move, so E1 registers again.
  Workbook before = WorkbookWith({{0U, 0U, 4U, "=SUM(A5:C30)"}, {0U, 31U, 2U, "=E1"}});
  Workbook after = WorkbookWith({{0U, 0U, 4U, "=SUM(A5:C30)"}, {0U, 28U, 2U, "=E1"}});
  StructuralEdit edit;
  edit.index = 9U;
  edit.count = 3U;
  edit.is_delete = true;
  edit.row_axis = true;
  edit.band = Band{1U, 3U};

  const std::vector<CellNodeId> again =
      before.recalc_engine().rekey_for_structural_edit(0U, edit, {CellNodeId{0U, 0U, 4U}}, {});
  RegisterAgainAndFinish(before, after, again);
  EXPECT_EQ(before.recalc_engine().structural_digest_for_testing(),
            after.recalc_engine().structural_digest_for_testing());
  std::uint64_t visited = 0U;
  EXPECT_TRUE(before.recalc_engine().dep_graph().has_cycle(&visited));
}

TEST(StructuralRekey, BandDeleteRebuildsAWholeRowRectangleACellMovesInto) {
  // Whole rows 5:30 cross the band and keep their extent; they are compact, so the rectangle stays and finish
  // rebuilds its formula-cell edges, which now include C29 and close a cycle through E1.
  Workbook before = WorkbookWith({{1U, 0U, 4U, "=SUM(Sheet1!5:30)"}, {0U, 31U, 2U, "=Sheet2!E1"}});
  Workbook after = WorkbookWith({{1U, 0U, 4U, "=SUM(Sheet1!5:30)"}, {0U, 28U, 2U, "=Sheet2!E1"}});
  StructuralEdit edit;
  edit.index = 9U;
  edit.count = 3U;
  edit.is_delete = true;
  edit.row_axis = true;
  edit.band = Band{1U, 3U};

  EXPECT_TRUE(before.recalc_engine().rekey_for_structural_edit(0U, edit, {}, {}).empty());
  RegisterAgainAndFinish(before, after, {});
  EXPECT_EQ(before.recalc_engine().structural_digest_for_testing(),
            after.recalc_engine().structural_digest_for_testing());
  std::uint64_t visited = 0U;
  EXPECT_TRUE(before.recalc_engine().dep_graph().has_cycle(&visited));
}

// A workbook with a book-scoped `Rate` (Sheet1!A1), a `Fn` LAMBDA, and a table `T` on Sheet2 A1:B40 with
// columns X and Y, then `formulas`.
Workbook WorkbookWithNamesAndTable(const std::vector<FormulaAt>& formulas) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");
  std::vector<DefinedName> names;
  names.push_back(DefinedName{"Rate", "=Sheet1!$A$1", -1, false, ""});
  names.push_back(DefinedName{"Fn", "=LAMBDA(x,x+1)", -1, false, ""});
  wb.set_defined_names(std::move(names));
  TableMetadata table;
  table.id = 1;
  table.name = "T";
  table.display_name = "T";
  table.ref = "A1:B40";
  table.sheet_index = 1;
  table.header_row = true;
  for (const char* column : {"X", "Y"}) {
    TableColumn entry;
    entry.id = static_cast<std::uint32_t>(table.columns.size() + 1U);
    entry.name = column;
    table.columns.push_back(std::move(entry));
  }
  std::vector<TableMetadata> tables;
  tables.push_back(std::move(table));
  wb.set_tables(std::move(tables));
  for (const FormulaAt& formula : formulas) {
    EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(formula.sheet, formula.row, formula.col, formula.text)))
        << formula.text;
  }
  return wb;
}

TEST(StructuralRekey, NameReadersAreFoundByScope) {
  Workbook wb = WorkbookWithNamesAndTable({{0U, 0U, 1U, "=Rate*2"},
                                           {1U, 0U, 1U, "=Sheet1!Rate"},
                                           {0U, 1U, 1U, "=[0]!Rate"},
                                           {0U, 2U, 1U, "=Other+1"},
                                           {0U, 3U, 1U, "=Fn(1)+SUM(A1:A3)"},
                                           {0U, 4U, 1U, "=T[X]"}});
  RecalcEngine& engine = wb.recalc_engine();
  const std::string rate = name_record_key("RATE");
  const CellNodeId b1{0U, 0U, 1U};
  const CellNodeId b2{0U, 1U, 1U};
  const CellNodeId sheet2_b1{1U, 0U, 1U};
  EXPECT_EQ(engine.dependents_of_names({NameRefKey{NameRefKey::kBookScope, rate}}),
            (std::vector<CellNodeId>{b1, b2, sheet2_b1}));
  EXPECT_EQ(engine.dependents_of_names({NameRefKey{0, rate}}), (std::vector<CellNodeId>{b1, b2, sheet2_b1}));
  EXPECT_EQ(engine.dependents_of_names({NameRefKey{1, rate}}), (std::vector<CellNodeId>{b2}));
  EXPECT_EQ(engine.dependents_of_names({NameRefKey{NameRefKey::kBookScope, name_record_key("other")}}),
            (std::vector<CellNodeId>{CellNodeId{0U, 2U, 1U}}));
  EXPECT_EQ(engine.dependents_of_names({NameRefKey{0, name_record_key("Fn")}}),
            (std::vector<CellNodeId>{CellNodeId{0U, 3U, 1U}}));
  EXPECT_TRUE(engine.dependents_of_names({NameRefKey{0, name_record_key("SUM")}}).empty())
      << "a call name that resolves to no defined name is not recorded";
  EXPECT_EQ(engine.dependents_of_tables({name_record_key("t")}), (std::vector<CellNodeId>{CellNodeId{0U, 4U, 1U}}));

  engine.unregister_formula(b1);
  EXPECT_EQ(engine.dependents_of_names({NameRefKey{NameRefKey::kBookScope, rate}}),
            (std::vector<CellNodeId>{b2, sheet2_b1}));
  engine.unregister_formula(sheet2_b1);
  engine.unregister_formula(b2);
  EXPECT_TRUE(engine.dependents_of_names({NameRefKey{NameRefKey::kBookScope, rate}}).empty());
}

TEST(StructuralRekey, MovedThisRowReadersRegisterAgain) {
  // D25 reads T[@Y] on Sheet2, which the insert on Sheet1 leaves in place: the reader moves to D27 and now
  // reads Sheet2!B27, which the cell rule does not give. E30 reads a name and moves by the cell rule.
  Workbook before = WorkbookWithNamesAndTable({{0U, 24U, 3U, "=T[@Y]"}, {0U, 29U, 4U, "=Rate+T[X]"}});
  Workbook after = WorkbookWithNamesAndTable({{0U, 26U, 3U, "=T[@Y]"}, {0U, 31U, 4U, "=Rate+T[X]"}});
  StructuralEdit edit;
  edit.index = 9U;
  edit.count = 2U;
  edit.row_axis = true;

  const std::vector<CellNodeId> again = before.recalc_engine().rekey_for_structural_edit(0U, edit, {}, {});
  EXPECT_EQ(again, (std::vector<CellNodeId>{CellNodeId{0U, 26U, 3U}}));
  RegisterAgainAndFinish(before, after, again);
  EXPECT_EQ(before.recalc_engine().structural_digest_for_testing(),
            after.recalc_engine().structural_digest_for_testing());
  EXPECT_EQ(before.recalc_engine().dependents_of_names({NameRefKey{0, name_record_key("Rate")}}),
            (std::vector<CellNodeId>{CellNodeId{0U, 31U, 4U}}));
}

TEST(StructuralRekey, TranslatedRectanglesMayTakeEachOthersOldExtent) {
  Workbook before = WorkbookWith({{0U, 0U, 2U, "=SUM(A13:A20)"}, {0U, 1U, 2U, "=SUM(A10:A17)"}});
  Workbook after = WorkbookWith({{0U, 0U, 2U, "=SUM(A10:A17)"}, {0U, 1U, 2U, "=SUM(A7:A14)"}});
  StructuralEdit edit;
  edit.index = 3U;
  edit.count = 3U;
  edit.is_delete = true;
  edit.row_axis = true;

  EXPECT_TRUE(before.recalc_engine()
                  .rekey_for_structural_edit(0U, edit, {}, {CellNodeId{0U, 0U, 2U}, CellNodeId{0U, 1U, 2U}})
                  .empty());
  RegisterAgainAndFinish(before, after, {});
  EXPECT_EQ(before.recalc_engine().structural_digest_for_testing(),
            after.recalc_engine().structural_digest_for_testing());
}

// ---------------------------------------------------------------------------
// A built-in taken as a value reads what its call would: the cell is a dynamic
// reader, so it follows the INDIRECT target and stays off the worker pool.
// ---------------------------------------------------------------------------

class BuiltinTakenAsValue : public ::testing::TestWithParam<bool> {};

TEST_P(BuiltinTakenAsValue, FollowsTheTargetAndIsScheduledAsADynamicReader) {
  const bool parallel = GetParam();
  Workbook wb = Workbook::create();
  wb.set_defined_names({DefinedName{"F", "=INDIRECT", -1, false, ""}});
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_text(0U, 0U, 0U, "B1")));
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 1U, Value::number(5.0))));
  const char* const formulas[] = {"=MAP(A1,INDIRECT)", "=LET(f,INDIRECT,f(A1))", "=F(A1)", "=C1+0", "=MAP(B1,SUM)"};
  for (std::uint32_t i = 0; i < 5U; ++i) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, 0U, 2U + i, formulas[i]))) << formulas[i];
  }
  const auto recalc = [&] {
    if (!parallel) {
      ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
      return;
    }
    SchedulerConfig cfg;
    cfg.num_threads = 4U;
    ASSERT_TRUE(static_cast<bool>(wb.recalc_parallel(default_registry(), cfg, nullptr)));
  };
  recalc();
  for (std::uint32_t col = 2U; col <= 5U; ++col) {
    EXPECT_EQ(CellValue(wb, 0U, 0U, col).as_number(), 5.0) << "col " << col;
  }

  const std::string digest = wb.recalc_engine().structural_digest_for_testing();
  for (const char* line : {"volatile 0:0:2 dynamic", "volatile 0:0:3 dynamic", "volatile 0:0:4 dynamic"}) {
    EXPECT_NE(digest.find(line), std::string::npos) << line << "\n" << digest;
  }
  EXPECT_EQ(digest.find("volatile 0:0:6"), std::string::npos) << digest;

  ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 0U, 1U, Value::number(7.0))));
  recalc();
  for (std::uint32_t col = 2U; col <= 6U; ++col) {
    EXPECT_EQ(CellValue(wb, 0U, 0U, col).as_number(), 7.0) << "col " << col;
  }
}

INSTANTIATE_TEST_SUITE_P(Drivers, BuiltinTakenAsValue, ::testing::Values(false, true),
                         [](const ::testing::TestParamInfo<bool>& param_info) {
                           return param_info.param ? "Parallel" : "Serial";
                         });

}  // namespace
}  // namespace formulon::eval
