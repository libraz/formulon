// Formula membership of compact rectangles and the edges it implies.
//
// A compact rectangle's implicit dependencies are the formula cells inside it, and a formula cell's implicit
// dependents are the rectangles covering it. The graph still stores these edges; each case compares the stored
// edges with the implicit ones after an edit and pins the differences the stored edges are known to carry: a
// formula that failed to parse after its rectangle was interned has no stored edge, and a formula overwritten by a
// literal keeps a stale one.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <initializer_list>
#include <iterator>
#include <unordered_set>
#include <utility>
#include <vector>

#include "cell.h"
#include "data_table.h"
#include "eval/dep_graph.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "gtest/gtest.h"
#include "merge_range.h"
#include "sheet.h"
#include "utils/a1_ref.h"
#include "value.h"
#include "workbook.h"

namespace formulon::eval {
namespace {

CellNodeId Key(std::size_t sheet, const char* a1) {
  std::uint32_t row = 0;
  std::uint32_t col = 0;
  EXPECT_TRUE(a1::parse_a1_ref(a1, &row, &col)) << a1;
  return CellNodeId{static_cast<std::uint16_t>(sheet), row, col};
}

void Put(Workbook& wb, std::size_t sheet, const char* a1, const char* formula) {
  const CellNodeId key = Key(sheet, a1);
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(sheet, key.row, key.col, formula))) << formula;
}

void PutNumber(Workbook& wb, std::size_t sheet, const char* a1, double value) {
  const CellNodeId key = Key(sheet, a1);
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(sheet, key.row, key.col, Value::number(value)))) << a1;
}

void Recalc(Workbook& wb) {
  EXPECT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
}

Value Cached(const Workbook& wb, std::size_t sheet, const char* a1) {
  const CellNodeId key = Key(sheet, a1);
  const Cell* cell = wb.sheet(sheet).cell_at(key.row, key.col);
  if (cell == nullptr) {
    ADD_FAILURE() << a1 << " is empty";
    return Value::blank();
  }
  return cell->cached_value;
}

double Number(const Workbook& wb, std::size_t sheet, const char* a1) {
  const Value value = Cached(wb, sheet, a1);
  if (!value.is_number()) {
    ADD_FAILURE() << a1 << " holds no number";
    return -1.0;
  }
  return value.as_number();
}

std::vector<CellNodeId> Sorted(std::vector<CellNodeId> cells) {
  std::sort(cells.begin(), cells.end(), CellNodeIdOrder{});
  cells.erase(std::unique(cells.begin(), cells.end()), cells.end());
  return cells;
}

const DepGraph& Graph(const Workbook& wb) {
  return wb.recalc_engine().dep_graph();
}

// Every cell holding formula text, over all sheets.
std::vector<CellNodeId> FormulaCells(const Workbook& wb) {
  std::vector<CellNodeId> out;
  for (std::size_t s = 0; s < wb.sheet_count(); ++s) {
    for (const CellAddress address : wb.sheet(s).all_formula_cells()) {
      out.push_back(CellNodeId{static_cast<std::uint16_t>(s), address.row, address.col});
    }
  }
  return out;
}

std::vector<CellNodeId> RangeNodes(const DepGraph& graph) {
  std::unordered_set<CellNodeId, CellNodeIdHash> nodes;
  graph.collect_nodes(&nodes);
  std::vector<CellNodeId> out;
  for (const CellNodeId node : nodes) {
    if (is_range_node(node)) {
      out.push_back(node);
    }
  }
  return Sorted(std::move(out));
}

// The rectangle `watcher` reads; fails when it reads none or several.
CellNodeId RangeOf(const DepGraph& graph, CellNodeId watcher) {
  std::vector<CellNodeId> ranges;
  for (const DepGraph::OutEdge& edge : graph.dependencies(watcher)) {
    if (is_range_node(edge.node)) {
      ranges.push_back(edge.node);
    }
  }
  if (ranges.size() != 1U) {
    ADD_FAILURE() << "watcher reads " << ranges.size() << " rectangles";
    return CellNodeId{};
  }
  return ranges.front();
}

std::vector<CellNodeId> ImplicitDependencies(const DepGraph& graph, CellNodeId node) {
  std::vector<DepGraph::OutEdge> edges;
  graph.implicit_dependencies(node, &edges);
  std::vector<CellNodeId> out;
  for (const DepGraph::OutEdge& edge : edges) {
    EXPECT_EQ(edge.sources, static_cast<std::uint8_t>(DepGraph::DependencySource::kAuthored));
    out.push_back(edge.node);
  }
  return Sorted(std::move(out));
}

std::vector<CellNodeId> ImplicitDependents(const DepGraph& graph, CellNodeId cell) {
  std::vector<CellNodeId> out;
  graph.implicit_dependents(cell, &out);
  return Sorted(std::move(out));
}

std::vector<CellNodeId> StoredDependencies(const DepGraph& graph, CellNodeId node) {
  std::vector<CellNodeId> out;
  for (const DepGraph::OutEdge& edge : graph.dependencies(node)) {
    out.push_back(edge.node);
  }
  return Sorted(std::move(out));
}

std::vector<CellNodeId> StoredRangeDependents(const DepGraph& graph, CellNodeId cell) {
  std::vector<CellNodeId> out;
  for (const CellNodeId node : graph.dependents(cell)) {
    if (is_range_node(node)) {
      out.push_back(node);
    }
  }
  return Sorted(std::move(out));
}

// Cells on which the stored and the implicit edges disagree, per direction.
struct ShadowDiff {
  std::vector<CellNodeId> forward_missing;  // Members a rectangle has no stored edge to.
  std::vector<CellNodeId> forward_stale;    // Stored rectangle edges to cells that are not members.
  std::vector<CellNodeId> reverse_missing;  // Members lacking a stored covering rectangle.
  std::vector<CellNodeId> reverse_stale;    // Cells with a stored covering rectangle that is not implicit.

  bool empty() const {
    return forward_missing.empty() && forward_stale.empty() && reverse_missing.empty() && reverse_stale.empty();
  }
};

void Difference(const std::vector<CellNodeId>& from, const std::vector<CellNodeId>& minus,
                std::vector<CellNodeId>* out) {
  std::set_difference(from.begin(), from.end(), minus.begin(), minus.end(), std::back_inserter(*out),
                      CellNodeIdOrder{});
}

ShadowDiff Shadow(const Workbook& wb) {
  const DepGraph& graph = Graph(wb);
  ShadowDiff diff;
  for (const CellNodeId range : RangeNodes(graph)) {
    const std::vector<CellNodeId> stored = StoredDependencies(graph, range);
    const std::vector<CellNodeId> implicit = ImplicitDependencies(graph, range);
    Difference(implicit, stored, &diff.forward_missing);
    Difference(stored, implicit, &diff.forward_stale);
  }
  std::unordered_set<CellNodeId, CellNodeIdHash> nodes;
  graph.collect_nodes(&nodes);
  std::vector<CellNodeId> cells = FormulaCells(wb);
  for (const CellNodeId node : nodes) {
    if (!is_range_node(node)) {
      cells.push_back(node);
    }
  }
  for (const CellNodeId cell : Sorted(std::move(cells))) {
    const std::vector<CellNodeId> stored = StoredRangeDependents(graph, cell);
    const std::vector<CellNodeId> implicit = ImplicitDependents(graph, cell);
    if (!std::includes(stored.begin(), stored.end(), implicit.begin(), implicit.end(), CellNodeIdOrder{})) {
      diff.reverse_missing.push_back(cell);
    }
    if (!std::includes(implicit.begin(), implicit.end(), stored.begin(), stored.end(), CellNodeIdOrder{})) {
      diff.reverse_stale.push_back(cell);
    }
  }
  diff.forward_missing = Sorted(std::move(diff.forward_missing));
  diff.forward_stale = Sorted(std::move(diff.forward_stale));
  return diff;
}

void ExpectNoShadowDiff(const Workbook& wb, const char* when) {
  const ShadowDiff diff = Shadow(wb);
  EXPECT_TRUE(diff.forward_missing.empty()) << when;
  EXPECT_TRUE(diff.forward_stale.empty()) << when;
  EXPECT_TRUE(diff.reverse_missing.empty()) << when;
  EXPECT_TRUE(diff.reverse_stale.empty()) << when;
}

// The cells of every formula and rectangle in the order Tarjan would evaluate them.
std::vector<CellNodeId> EvaluationOrder(const Workbook& wb) {
  const DepGraph& graph = Graph(wb);
  std::vector<CellNodeId> nodes = FormulaCells(wb);
  for (const CellNodeId range : RangeNodes(graph)) {
    nodes.push_back(range);
  }
  std::sort(nodes.begin(), nodes.end(), CellNodeIdOrder{});
  std::vector<CellNodeId> out;
  for (const ComponentCells component : graph.tarjan_scc_subset(nodes)) {
    for (const CellNodeId cell : cells_of_component(component)) {
      out.push_back(cell);
    }
  }
  return out;
}

// A formula that fails to parse inside a rectangle; the rectangle's reader must see its #NAME?.
Workbook ParseFailureInside(bool watcher_first) {
  Workbook wb = Workbook::create();
  if (watcher_first) {
    Put(wb, 0U, "B1", "=SUM(A1:A2000)");
    Put(wb, 0U, "A5", "=Sheet1!SUM(1)");
  } else {
    Put(wb, 0U, "A5", "=Sheet1!SUM(1)");
    Put(wb, 0U, "B1", "=SUM(A1:A2000)");
  }
  Recalc(wb);
  return wb;
}

// Enabled with the implicit rule.
TEST(RangeMembership, DISABLED_ParseFailureReachesWatcherInBothOrders) {
  for (const bool watcher_first : {true, false}) {
    const Workbook wb = ParseFailureInside(watcher_first);
    const Value watcher = Cached(wb, 0U, "B1");
    ASSERT_TRUE(watcher.is_error()) << watcher_first;
    EXPECT_EQ(watcher.as_error(), ErrorCode::Name) << watcher_first;
  }
}

TEST(RangeMembership, ParseFailureIsImplicitMember) {
  for (const bool watcher_first : {true, false}) {
    const Workbook wb = ParseFailureInside(watcher_first);
    const DepGraph& graph = Graph(wb);
    const CellNodeId failed = Key(0U, "A5");
    const CellNodeId range = RangeOf(graph, Key(0U, "B1"));
    EXPECT_TRUE(graph.is_formula_member(failed)) << watcher_first;
    EXPECT_EQ(ImplicitDependencies(graph, range), std::vector<CellNodeId>{failed}) << watcher_first;
    EXPECT_EQ(ImplicitDependents(graph, failed), std::vector<CellNodeId>{range}) << watcher_first;
    const ShadowDiff diff = Shadow(wb);
    if (watcher_first) {
      EXPECT_EQ(diff.forward_missing, std::vector<CellNodeId>{failed});
      EXPECT_EQ(diff.reverse_missing, std::vector<CellNodeId>{failed});
      EXPECT_TRUE(diff.forward_stale.empty());
      EXPECT_TRUE(diff.reverse_stale.empty());
    } else {
      EXPECT_TRUE(diff.empty());
    }
  }
}

// A formula inside a rectangle overwritten by a literal, before or after the rectangle is interned.
Workbook OverwrittenInside(bool watcher_first) {
  Workbook wb = Workbook::create();
  PutNumber(wb, 0U, "A1", 3.0);
  if (watcher_first) {
    Put(wb, 0U, "C1", "=SUM(A1:A2000)");
  }
  Put(wb, 0U, "A10", "=A1*2");
  Recalc(wb);
  PutNumber(wb, 0U, "A10", 5.0);
  if (!watcher_first) {
    Put(wb, 0U, "C1", "=SUM(A1:A2000)");
  }
  Recalc(wb);
  return wb;
}

TEST(RangeMembership, OverwrittenFormulaLeavesOnlyAStaleStoredEdge) {
  const Workbook first = OverwrittenInside(true);
  const Workbook second = OverwrittenInside(false);
  EXPECT_EQ(Number(first, 0U, "C1"), 8.0);
  EXPECT_EQ(Number(second, 0U, "C1"), 8.0);
  EXPECT_EQ(first.recalc_engine().has_cycle_state(), second.recalc_engine().has_cycle_state());
  EXPECT_EQ(first.recalc_engine().unresolved_cycle_cells(0U), second.recalc_engine().unresolved_cycle_cells(0U));
  EXPECT_EQ(EvaluationOrder(first), EvaluationOrder(second));

  const CellNodeId overwritten = Key(0U, "A10");
  EXPECT_FALSE(Graph(first).is_formula_member(overwritten));
  EXPECT_TRUE(ImplicitDependents(Graph(first), overwritten).empty());
  const ShadowDiff diff = Shadow(first);
  EXPECT_EQ(diff.forward_stale, std::vector<CellNodeId>{overwritten});
  EXPECT_EQ(diff.reverse_stale, std::vector<CellNodeId>{overwritten});
  EXPECT_TRUE(diff.forward_missing.empty());
  EXPECT_TRUE(diff.reverse_missing.empty());
  EXPECT_TRUE(Shadow(second).empty());
}

TEST(RangeMembership, ReleasedRectangleIdReusedInOneEdit) {
  Workbook wb = Workbook::create();
  Put(wb, 0U, "C1", "=SUM(A1:A2000)");
  Put(wb, 0U, "A5", "=1");
  Put(wb, 0U, "B5", "=2");
  Recalc(wb);
  const CellNodeId watcher = Key(0U, "C1");
  const CellNodeId first = RangeOf(Graph(wb), watcher);
  EXPECT_EQ(ImplicitDependencies(Graph(wb), first), std::vector<CellNodeId>{Key(0U, "A5")});

  // The rewrite releases A1:A2000 and interns B1:B2000 into the freed slot.
  Put(wb, 0U, "C1", "=SUM(B1:B2000)");
  Recalc(wb);
  const CellNodeId second = RangeOf(Graph(wb), watcher);
  EXPECT_EQ(second, first);
  EXPECT_EQ(ImplicitDependencies(Graph(wb), second), std::vector<CellNodeId>{Key(0U, "B5")});
  EXPECT_TRUE(ImplicitDependents(Graph(wb), Key(0U, "A5")).empty());
  ExpectNoShadowDiff(wb, "reused");
  EXPECT_EQ(Number(wb, 0U, "C1"), 2.0);

  PutNumber(wb, 0U, "C1", 0.0);
  EXPECT_TRUE(RangeNodes(Graph(wb)).empty());
  EXPECT_TRUE(ImplicitDependencies(Graph(wb), second).empty());
  EXPECT_TRUE(ImplicitDependents(Graph(wb), Key(0U, "B5")).empty());
}

TEST(RangeMembership, LiteralReadByCellHasNoImplicitRangeDependents) {
  Workbook wb = Workbook::create();
  PutNumber(wb, 0U, "A5", 7.0);
  Put(wb, 0U, "C1", "=A5*2");
  Put(wb, 0U, "C2", "=SUM(A1:A2000)");
  Put(wb, 0U, "A6", "=A5+1");
  Recalc(wb);
  const DepGraph& graph = Graph(wb);
  const CellNodeId literal = Key(0U, "A5");
  EXPECT_FALSE(graph.is_formula_member(literal));
  EXPECT_TRUE(ImplicitDependents(graph, literal).empty());
  std::vector<CellNodeId> readers(graph.dependents(literal).begin(), graph.dependents(literal).end());
  EXPECT_EQ(Sorted(std::move(readers)), (std::vector<CellNodeId>{Key(0U, "C1"), Key(0U, "A6")}));
  const CellNodeId range = RangeOf(graph, Key(0U, "C2"));
  EXPECT_EQ(ImplicitDependents(graph, Key(0U, "A6")), std::vector<CellNodeId>{range});
  ExpectNoShadowDiff(wb, "literal");
  EXPECT_EQ(Number(wb, 0U, "C2"), 15.0);
}

TEST(RangeMembership, SheetAddMoveRemoveRebuildsMembership) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(static_cast<bool>(wb.add_sheet_entered("Sheet2")));
  Put(wb, 1U, "A1", "=SUM(Sheet1!A1:A2000)");
  Put(wb, 0U, "A5", "=1");
  Put(wb, 0U, "A6", "=Sheet1!SUM(1)");
  Recalc(wb);
  EXPECT_EQ(Shadow(wb).forward_missing, std::vector<CellNodeId>{Key(0U, "A6")});

  ASSERT_TRUE(static_cast<bool>(wb.add_sheet_entered("Front", 0U)));
  ExpectNoShadowDiff(wb, "added");
  EXPECT_TRUE(Graph(wb).is_formula_member(Key(1U, "A6")));
  ASSERT_TRUE(static_cast<bool>(wb.move_sheet(0U, 2U)));
  ExpectNoShadowDiff(wb, "moved");
  ASSERT_EQ(wb.sheet(2U).name(), "Front");
  ASSERT_TRUE(static_cast<bool>(wb.remove_sheet(2U)));
  ExpectNoShadowDiff(wb, "removed");
  EXPECT_TRUE(Graph(wb).is_formula_member(Key(0U, "A5")));
  EXPECT_TRUE(Graph(wb).is_formula_member(Key(0U, "A6")));
  Recalc(wb);
  const Value watcher = Cached(wb, 1U, "A1");
  ASSERT_TRUE(watcher.is_error());
  EXPECT_EQ(watcher.as_error(), ErrorCode::Name);
}

TEST(RangeMembership, RowEditsThroughRectangleRelocateMembers) {
  Workbook wb = Workbook::create();
  Put(wb, 0U, "A5", "=1");
  Put(wb, 0U, "A10", "=2");
  PutNumber(wb, 0U, "A7", 4.0);
  Put(wb, 0U, "C1", "=SUM(A:A)");
  Put(wb, 0U, "C2", "=SUM(A1:A2000)");
  Recalc(wb);
  ExpectNoShadowDiff(wb, "setup");

  ASSERT_TRUE(static_cast<bool>(wb.insert_rows(0U, 2U, 2U)));
  ExpectNoShadowDiff(wb, "inserted");
  const DepGraph& graph = Graph(wb);
  EXPECT_TRUE(graph.is_formula_member(Key(0U, "A7")));
  EXPECT_TRUE(graph.is_formula_member(Key(0U, "A12")));
  EXPECT_FALSE(graph.is_formula_member(Key(0U, "A5")));
  EXPECT_FALSE(graph.is_formula_member(Key(0U, "A10")));
  Recalc(wb);
  EXPECT_EQ(Number(wb, 0U, "C1"), 7.0);
  EXPECT_EQ(Number(wb, 0U, "C2"), 7.0);

  ASSERT_TRUE(static_cast<bool>(wb.delete_rows(0U, 6U, 1U)));
  ExpectNoShadowDiff(wb, "deleted");
  EXPECT_FALSE(Graph(wb).is_formula_member(Key(0U, "A7")));
  EXPECT_TRUE(Graph(wb).is_formula_member(Key(0U, "A11")));
  Recalc(wb);
  EXPECT_EQ(Number(wb, 0U, "C1"), 6.0);
  EXPECT_EQ(Number(wb, 0U, "C2"), 6.0);
}

TEST(RangeMembership, ArrayBlockAndDataTableInsideRectangle) {
  Workbook wb = Workbook::create();
  Put(wb, 0U, "G1", "=SUM(D1:E2000)");
  PutNumber(wb, 0U, "A1", 1.0);
  Put(wb, 0U, "D1", "=A1*2");
  for (std::uint32_t k = 0; k < 3U; ++k) {
    EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0U, 1U + k, 2U, Value::number(10.0 * (k + 1U)))));
  }
  DataTableInput input;
  input.present = true;
  input.row = 0U;
  input.col = 0U;
  ASSERT_TRUE(static_cast<bool>(wb.add_data_table(0U, MergeRange{1U, 3U, 3U, 3U}, DataTableInput{}, input)));
  ASSERT_TRUE(static_cast<bool>(wb.set_array_formula(0U, 9U, 4U, 3U, 1U, "=A1:A3*2")));
  Put(wb, 0U, "G2", "=SUM(D1:E3000)");
  Recalc(wb);
  ExpectNoShadowDiff(wb, "array and table");
  const DepGraph& graph = Graph(wb);
  EXPECT_TRUE(graph.is_formula_member(Key(0U, "D1")));
  EXPECT_TRUE(graph.is_formula_member(Key(0U, "E10")));
  EXPECT_FALSE(graph.is_formula_member(Key(0U, "E11")));
  EXPECT_FALSE(graph.is_formula_member(Key(0U, "D2")));
}

}  // namespace
}  // namespace formulon::eval
