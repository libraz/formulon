//
// Unit tests for the workbook-wide cell dependency graph.

#include "eval/dep_graph.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <functional>
#include <initializer_list>
#include <unordered_set>
#include <vector>

#include "eval/dep_extractor.h"
#include "eval/range_dep_index.h"
#include "gtest/gtest.h"

namespace formulon::eval {
namespace {

CellNodeId Make(std::uint16_t sheet, std::uint32_t row, std::uint32_t col) {
  return CellNodeId{sheet, row, col};
}

// Sorts a vector<CellNodeId> by (sheet, row, col) so order-insensitive
// comparisons are easy.
std::vector<CellNodeId> Sorted(std::vector<CellNodeId> v) {
  std::sort(v.begin(), v.end(), [](CellNodeId a, CellNodeId b) {
    if (a.sheet_id != b.sheet_id)
      return a.sheet_id < b.sheet_id;
    if (a.row != b.row)
      return a.row < b.row;
    return a.col < b.col;
  });
  return v;
}

// One vector per component of `list`, in order.
std::vector<std::vector<CellNodeId>> Lists(const ComponentList& list) {
  std::vector<std::vector<CellNodeId>> out;
  for (const ComponentCells component : list) {
    out.emplace_back(component.begin(), component.end());
  }
  return out;
}

// SCCs of the subgraph induced by `nodes`.
std::vector<std::vector<CellNodeId>> Scc(const DepGraph& g, std::initializer_list<CellNodeId> nodes) {
  return Lists(g.tarjan_scc_subset(std::vector<CellNodeId>(nodes)));
}

// Index of the SCC containing `id` in `sccs`, or -1.
int SccIndexOf(const std::vector<std::vector<CellNodeId>>& sccs, CellNodeId id) {
  for (std::size_t i = 0; i < sccs.size(); ++i) {
    for (CellNodeId v : sccs[i]) {
      if (v == id)
        return static_cast<int>(i);
    }
  }
  return -1;
}

// Row shift on one sheet: rows at or past `index` move by `delta`; with a negative delta the rows
// `[index + delta, index)` are removed.
struct RowShift {
  std::uint32_t index;
  std::int32_t delta;
};

bool ApplyRowShift(const void* context, std::uint32_t& row, std::uint32_t& /*col*/) noexcept {
  const RowShift& shift = *static_cast<const RowShift*>(context);
  if (shift.delta < 0 && row < shift.index && row >= shift.index - static_cast<std::uint32_t>(-shift.delta)) {
    return false;
  }
  if (row >= shift.index) {
    row = static_cast<std::uint32_t>(static_cast<std::int64_t>(row) + shift.delta);
  }
  return true;
}

TEST(DepGraph, EmptyGraph) {
  DepGraph g;
  EXPECT_TRUE(g.empty());
  EXPECT_EQ(g.node_count(), 0u);
  EXPECT_TRUE(Scc(g, {}).empty());
  EXPECT_TRUE(g.dependents_of(Make(0, 0, 0)).empty());
  EXPECT_TRUE(g.dependencies_of(Make(0, 0, 0)).empty());
}

TEST(DepGraph, SingleEdge) {
  DepGraph g;
  CellNodeId a = Make(0, 0, 0);
  CellNodeId b = Make(0, 0, 1);
  g.add_dependency(a, b);

  EXPECT_FALSE(g.empty());
  EXPECT_EQ(g.node_count(), 2u);
  EXPECT_EQ(g.dependencies_of(a), std::vector<CellNodeId>{b});
  EXPECT_EQ(g.dependents_of(b), std::vector<CellNodeId>{a});
  EXPECT_TRUE(g.dependents_of(a).empty());
  EXPECT_TRUE(g.dependencies_of(b).empty());
  const DependencyList out = g.dependencies(a);
  ASSERT_NE(out.begin(), out.end());
  EXPECT_EQ((*out.begin()).node, b);
  EXPECT_EQ(++out.begin(), out.end());
  EXPECT_TRUE(g.dependencies(b).empty());
}

TEST(DepGraph, ClassifiesCyclicComponents) {
  DepGraph g;
  const CellNodeId a = Make(0, 0, 0);
  const CellNodeId b = Make(0, 0, 1);
  const CellNodeId c = Make(0, 0, 2);
  g.add_dependency(a, a);
  g.add_dependency(b, c);
  g.add_dependency(c, b);

  EXPECT_FALSE(is_cyclic_component({}, g));
  EXPECT_TRUE(is_cyclic_component(std::vector<CellNodeId>{a}, g));
  EXPECT_FALSE(is_cyclic_component(std::vector<CellNodeId>{b}, g));
  EXPECT_TRUE(is_cyclic_component(std::vector<CellNodeId>{b, c}, g));
}

TEST(DepGraph, IdempotentAddDependency) {
  DepGraph g;
  CellNodeId a = Make(0, 1, 1);
  CellNodeId b = Make(0, 1, 2);
  g.add_dependency(a, b);
  g.add_dependency(a, b);
  g.add_dependency(a, b);

  // Both adjacency lists must contain exactly one entry.
  EXPECT_EQ(g.dependencies_of(a).size(), 1u);
  EXPECT_EQ(g.dependents_of(b).size(), 1u);
}

// A dependent wider than its dependencies' in lists (a range node's fan-out):
// repeats, lookups and removals of single pairs stay exact.
TEST(DepGraph, WideDependentFindsPairsThroughEitherSide) {
  constexpr std::uint32_t kWidth = 40U;
  DepGraph g;
  const CellNodeId wide = Make(0, 0, 0);
  const CellNodeId other = Make(0, 0, 1);
  std::vector<CellNodeId> cells;
  for (std::uint32_t row = 1U; row <= kWidth; ++row) {
    cells.push_back(Make(0, row, 2));
    g.add_dependency(wide, cells.back());
  }
  g.add_dependency(other, cells[5]);
  g.add_dependency(wide, cells[5]);
  g.add_dependency(wide, cells[kWidth - 1U]);

  EXPECT_EQ(g.dependencies_of(wide), cells);
  EXPECT_EQ(g.source_edge_count(DepGraph::DependencySource::kAuthored), kWidth + 1U);
  EXPECT_TRUE(g.has_dependency_source(wide, cells[5], DepGraph::DependencySource::kAuthored));
  EXPECT_FALSE(g.has_dependency_source(wide, cells[5], DepGraph::DependencySource::kDynamicReference));
  EXPECT_FALSE(g.has_dependency_source(wide, other, DepGraph::DependencySource::kAuthored));
  EXPECT_FALSE(g.has_dependency_source(wide, Make(0, 99, 2), DepGraph::DependencySource::kAuthored));

  g.replace_dynamic_dependencies(wide, {cells[7]});
  EXPECT_TRUE(g.has_dependency_source(wide, cells[7], DepGraph::DependencySource::kAuthored));
  EXPECT_TRUE(g.has_dependency_source(wide, cells[7], DepGraph::DependencySource::kDynamicReference));

  g.remove_node(cells[5]);
  g.remove_node(cells[7]);
  EXPECT_EQ(g.dependencies_of(wide).size(), kWidth - 2U);
  EXPECT_TRUE(g.dependencies_of(other).empty());
  EXPECT_FALSE(g.has_dynamic_dependencies(wide));
  EXPECT_EQ(g.source_edge_count(DepGraph::DependencySource::kAuthored), kWidth - 2U);
  EXPECT_EQ(g.source_edge_count(DepGraph::DependencySource::kDynamicReference), 0U);
}

TEST(DepGraph, SourceProvenancePreservesStaticOverlap) {
  DepGraph g;
  const CellNodeId watcher = Make(0, 1, 0);
  const CellNodeId producer = Make(0, 2, 0);
  g.add_dependency(watcher, producer);

  const auto delta = g.replace_dependencies(DepGraph::DependencySource::kSpillFootprint, {{watcher, producer}});
  ASSERT_EQ(delta.added.size(), 1U);
  EXPECT_TRUE(g.has_dependency_source(watcher, producer, DepGraph::DependencySource::kAuthored));
  EXPECT_TRUE(g.has_dependency_source(watcher, producer, DepGraph::DependencySource::kSpillFootprint));
  EXPECT_EQ(g.dependencies_of(watcher), std::vector<CellNodeId>{producer});

  const auto removed = g.replace_dependencies(DepGraph::DependencySource::kSpillFootprint, {});
  ASSERT_EQ(removed.removed.size(), 1U);
  EXPECT_TRUE(g.has_dependency_source(watcher, producer, DepGraph::DependencySource::kAuthored));
  EXPECT_FALSE(g.has_dependency_source(watcher, producer, DepGraph::DependencySource::kSpillFootprint));
  EXPECT_EQ(g.dependencies_of(watcher), std::vector<CellNodeId>{producer});
  EXPECT_EQ(g.source_edge_count(DepGraph::DependencySource::kSpillFootprint), 0U);
  EXPECT_EQ(g.source_edge_count(DepGraph::DependencySource::kAuthored), 1U);
}

TEST(DepGraph, DynamicProvenanceCoexistsWithOtherSources) {
  DepGraph g;
  const CellNodeId reader = Make(0, 1, 0);
  const CellNodeId authored = Make(0, 2, 0);
  const CellNodeId learned = Make(0, 3, 0);
  g.add_dependency(reader, authored);
  g.replace_dynamic_dependencies(reader, {authored, learned});
  EXPECT_TRUE(g.has_dependency_source(reader, authored, DepGraph::DependencySource::kDynamicReference));
  EXPECT_TRUE(g.has_dependency_source(reader, learned, DepGraph::DependencySource::kDynamicReference));
  const std::uint64_t revision = g.revision();
  g.replace_dynamic_dependencies(reader, {authored, learned});
  EXPECT_EQ(g.revision(), revision);
  EXPECT_TRUE(g.has_dynamic_dependencies(reader));
  EXPECT_FALSE(g.is_dynamic_only_edge(reader, authored));
  EXPECT_TRUE(g.is_dynamic_only_edge(reader, learned));
  EXPECT_EQ(g.source_edge_count(DepGraph::DependencySource::kDynamicReference), 2U);

  g.clear_dynamic_dependencies_of(reader);
  EXPECT_FALSE(g.has_dynamic_dependencies(reader));
  EXPECT_TRUE(g.has_dependency_source(reader, authored, DepGraph::DependencySource::kAuthored));
  EXPECT_EQ(g.dependencies_of(reader), std::vector<CellNodeId>{authored});
  EXPECT_EQ(g.source_edge_count(DepGraph::DependencySource::kDynamicReference), 0U);
}

TEST(DepGraph, DynamicReplacementFollowsReadOrderWithoutRevisionForSameSet) {
  DepGraph g;
  const CellNodeId reader = Make(0, 1, 0);
  const CellNodeId authored = Make(0, 2, 0);
  const CellNodeId first = Make(0, 3, 0);
  const CellNodeId second = Make(0, 4, 0);
  const CellNodeId third = Make(0, 5, 0);
  g.add_dependency(reader, authored);
  g.replace_dynamic_dependencies(reader, {first, second});
  ASSERT_EQ(g.dependencies_of(reader), (std::vector<CellNodeId>{authored, first, second}));

  const std::uint64_t revision = g.revision();
  g.replace_dynamic_dependencies(reader, {second, first});
  EXPECT_EQ(g.revision(), revision);
  EXPECT_EQ(g.dependencies_of(reader), (std::vector<CellNodeId>{authored, second, first}));

  g.replace_dynamic_dependencies(reader, {third, first});
  EXPECT_NE(g.revision(), revision);
  EXPECT_EQ(g.dependencies_of(reader), (std::vector<CellNodeId>{authored, third, first}));
}

TEST(DepGraph, DynamicReplacementMovesLaterStaticEdgesAheadInTheirOrder) {
  DepGraph g;
  const CellNodeId reader = Make(0, 1, 0);
  const CellNodeId first = Make(0, 2, 0);
  const CellNodeId second = Make(0, 3, 0);
  const CellNodeId early = Make(0, 4, 0);
  const CellNodeId late = Make(0, 5, 0);
  const CellNodeId later = Make(0, 6, 0);
  g.add_dependency(reader, early);
  g.replace_dynamic_dependencies(reader, {first, second});
  g.add_dependency(reader, late);
  g.add_dependency(reader, later);
  ASSERT_EQ(g.dependencies_of(reader), (std::vector<CellNodeId>{early, first, second, late, later}));

  g.replace_dynamic_dependencies(reader, {second, first});
  EXPECT_EQ(g.dependencies_of(reader), (std::vector<CellNodeId>{early, late, later, second, first}));
}

TEST(DepGraph, SourceReplacementAddsEdgesInDesiredOrder) {
  DepGraph g;
  const CellNodeId anchor = Make(0, 0, 0);
  std::vector<DepGraph::Edge> desired;
  std::vector<CellNodeId> readers;
  for (std::uint32_t i = 0; i < 64U; ++i) {
    const CellNodeId reader = Make(0, 200U - (i * 3U), i % 7U);
    readers.push_back(reader);
    desired.emplace_back(reader, anchor);
    desired.emplace_back(reader, Make(0, 1U, 63U - i));
  }
  desired.push_back(desired.front());
  g.replace_dependencies(DepGraph::DependencySource::kSpillFootprint, desired);
  EXPECT_EQ(g.dependents_of(anchor), readers);
  EXPECT_EQ(g.dependencies_of(readers.front()), (std::vector<CellNodeId>{anchor, Make(0, 1, 63)}));
}

TEST(DepGraph, BulkDynamicClearPreservesSourcesOrderAndNodeCounts) {
  DepGraph g;
  const CellNodeId reader = Make(0, 10, 0);
  const CellNodeId incoming_reader = Make(0, 9, 0);
  const CellNodeId authored_only = Make(0, 11, 0);
  const CellNodeId dynamic_only = Make(0, 12, 0);
  const CellNodeId authored_dynamic = Make(0, 13, 0);
  const CellNodeId spill_dynamic = Make(0, 14, 0);
  const CellNodeId virtual_range = range_node(7U);

  g.add_dependency(incoming_reader, reader);
  g.add_dependency(reader, authored_only);
  g.add_dependency(reader, authored_dynamic);
  g.replace_dependencies(DepGraph::DependencySource::kSpillFootprint, {{reader, spill_dynamic}});
  g.add_dependency(reader, reader);
  g.replace_dynamic_dependencies(reader, {dynamic_only, authored_dynamic, spill_dynamic, reader, virtual_range});

  ASSERT_EQ(g.dependencies_of(reader), (std::vector<CellNodeId>{authored_only, authored_dynamic, spill_dynamic, reader,
                                                                dynamic_only, virtual_range}));
  ASSERT_EQ(g.source_edge_count(DepGraph::DependencySource::kAuthored), 4U);
  ASSERT_EQ(g.source_edge_count(DepGraph::DependencySource::kSpillFootprint), 1U);
  ASSERT_EQ(g.source_edge_count(DepGraph::DependencySource::kDynamicReference), 5U);
  ASSERT_EQ(g.node_count(), 6U);

  g.clear_dynamic_dependencies_of(reader);

  EXPECT_FALSE(g.has_dynamic_dependencies(reader));
  EXPECT_EQ(g.dependencies_of(reader),
            (std::vector<CellNodeId>{authored_only, authored_dynamic, spill_dynamic, reader}));
  EXPECT_EQ(Sorted(g.dependents_of(reader)), Sorted({incoming_reader, reader}));
  EXPECT_TRUE(g.dependents_of(dynamic_only).empty());
  EXPECT_TRUE(g.dependents_of(virtual_range).empty());
  EXPECT_TRUE(g.has_dependency_source(reader, authored_dynamic, DepGraph::DependencySource::kAuthored));
  EXPECT_TRUE(g.has_dependency_source(reader, spill_dynamic, DepGraph::DependencySource::kSpillFootprint));
  EXPECT_FALSE(g.has_dependency_source(reader, spill_dynamic, DepGraph::DependencySource::kDynamicReference));
  EXPECT_EQ(g.source_edge_count(DepGraph::DependencySource::kAuthored), 4U);
  EXPECT_EQ(g.source_edge_count(DepGraph::DependencySource::kSpillFootprint), 1U);
  EXPECT_EQ(g.source_edge_count(DepGraph::DependencySource::kDynamicReference), 0U);
  EXPECT_EQ(g.node_count(), 5U);
}

TEST(DepGraph, BulkClearRemovesEveryProvenanceButKeepsIncomingEdges) {
  DepGraph g;
  const CellNodeId dependent = Make(0, 20, 0);
  const CellNodeId upstream = Make(0, 19, 0);
  const CellNodeId authored_target = Make(0, 21, 0);
  const CellNodeId dynamic_target = Make(0, 22, 0);
  const CellNodeId shared_target = Make(0, 23, 0);
  const CellNodeId peer = Make(0, 24, 0);
  const CellNodeId virtual_range = range_node(9U);

  g.add_dependency(upstream, dependent);
  g.add_dependency(dependent, authored_target);
  g.add_dependency(dependent, shared_target);
  g.add_dependency(dependent, dependent);
  g.replace_dynamic_dependencies(dependent, {dynamic_target, shared_target, dependent});
  g.add_dependency(dependent, virtual_range);
  g.add_dependency(peer, shared_target);
  g.replace_dynamic_dependencies(peer, {shared_target});
  g.replace_dependencies(DepGraph::DependencySource::kSpillFootprint,
                         {{dependent, shared_target}, {peer, shared_target}});

  ASSERT_EQ(g.node_count(), 6U);
  ASSERT_EQ(g.source_edge_count(DepGraph::DependencySource::kAuthored), 6U);
  ASSERT_EQ(g.source_edge_count(DepGraph::DependencySource::kSpillFootprint), 2U);
  ASSERT_EQ(g.source_edge_count(DepGraph::DependencySource::kDynamicReference), 4U);

  g.clear_dependencies_of(dependent);

  EXPECT_TRUE(g.dependencies_of(dependent).empty());
  EXPECT_EQ(g.dependents_of(dependent), std::vector<CellNodeId>{upstream});
  EXPECT_TRUE(g.dependents_of(authored_target).empty());
  EXPECT_TRUE(g.dependents_of(dynamic_target).empty());
  EXPECT_EQ(g.dependents_of(shared_target), std::vector<CellNodeId>{peer});
  EXPECT_TRUE(g.dependents_of(virtual_range).empty());
  EXPECT_FALSE(g.has_dynamic_dependencies(dependent));
  EXPECT_EQ(g.source_edge_count(DepGraph::DependencySource::kAuthored), 2U);
  EXPECT_EQ(g.source_edge_count(DepGraph::DependencySource::kSpillFootprint), 1U);
  EXPECT_EQ(g.source_edge_count(DepGraph::DependencySource::kDynamicReference), 1U);
  EXPECT_EQ(g.node_count(), 4U);
}

TEST(DepGraph, NodeRemovalPurgesDynamicProvenance) {
  DepGraph g;
  const CellNodeId reader = Make(0, 1, 0);
  const CellNodeId other_reader = Make(0, 4, 0);
  const CellNodeId target = Make(0, 3, 0);
  g.replace_dynamic_dependencies(reader, {target});
  g.replace_dynamic_dependencies(other_reader, {target});
  g.remove_node(target);
  EXPECT_FALSE(g.has_dynamic_dependencies(reader));
  EXPECT_FALSE(g.has_dynamic_dependencies(other_reader));
  g.replace_dynamic_dependencies(reader, {target});
  g.clear_dependencies_of(reader);
  EXPECT_FALSE(g.has_dynamic_dependencies(reader));
  EXPECT_EQ(g.source_edge_count(DepGraph::DependencySource::kDynamicReference), 0U);
  EXPECT_TRUE(g.empty());
}

TEST(DepGraph, RemoveHighIndegreeNodePreservesOwnerSourcesAndCounts) {
  constexpr std::size_t kReaderCount = 64U;
  DepGraph g;
  const CellNodeId target = Make(0, 100, 0);
  const CellNodeId target_output = Make(0, 101, 0);
  const CellNodeId shared_dependency = Make(0, 102, 0);
  const CellNodeId survivor = Make(0, 300, 0);
  const CellNodeId survivor_dependency = Make(0, 301, 0);
  std::vector<CellNodeId> readers;
  std::vector<DepGraph::Edge> spill_edges;
  readers.reserve(kReaderCount);
  spill_edges.reserve(kReaderCount / 3U + 3U);

  for (std::size_t i = 0U; i < kReaderCount; ++i) {
    const CellNodeId reader = Make(0, static_cast<std::uint32_t>(200U + i), 0);
    readers.push_back(reader);
    g.add_dependency(reader, target);
    std::vector<CellNodeId> dynamic;
    if (i % 2U == 0U) {
      dynamic.push_back(target);
    }
    if (i % 3U == 0U) {
      spill_edges.emplace_back(reader, target);
    }
    if (i % 4U == 0U) {
      g.add_dependency(reader, shared_dependency);
      if (i % 12U == 0U) {
        dynamic.push_back(shared_dependency);
      }
    }
    g.replace_dynamic_dependencies(reader, dynamic);
  }
  g.add_dependency(target, target_output);
  g.add_dependency(target, target);
  g.replace_dynamic_dependencies(target, {target});
  g.add_dependency(survivor, survivor_dependency);
  g.replace_dynamic_dependencies(survivor, {survivor_dependency});
  spill_edges.emplace_back(target, target_output);
  spill_edges.emplace_back(target, target);
  spill_edges.emplace_back(survivor, survivor_dependency);
  g.replace_dependencies(DepGraph::DependencySource::kSpillFootprint, spill_edges);

  ASSERT_EQ(g.node_count(), 69U);
  ASSERT_EQ(g.source_edge_count(DepGraph::DependencySource::kAuthored), 83U);
  ASSERT_EQ(g.source_edge_count(DepGraph::DependencySource::kSpillFootprint), 25U);
  ASSERT_EQ(g.source_edge_count(DepGraph::DependencySource::kDynamicReference), 40U);

  g.remove_node(target);

  EXPECT_TRUE(g.dependencies_of(target).empty());
  EXPECT_TRUE(g.dependents_of(target).empty());
  EXPECT_TRUE(g.dependents_of(target_output).empty());
  EXPECT_EQ(g.dependencies_of(survivor), std::vector<CellNodeId>{survivor_dependency});
  EXPECT_TRUE(g.has_dependency_source(survivor, survivor_dependency, DepGraph::DependencySource::kAuthored));
  EXPECT_TRUE(g.has_dependency_source(survivor, survivor_dependency, DepGraph::DependencySource::kSpillFootprint));
  EXPECT_TRUE(g.has_dependency_source(survivor, survivor_dependency, DepGraph::DependencySource::kDynamicReference));
  for (std::size_t i = 0U; i < readers.size(); ++i) {
    const bool keeps_an_edge = i % 4U == 0U;
    const bool keeps_dynamic_edge = i % 12U == 0U;
    EXPECT_FALSE(g.has_dependency_source(readers[i], target, DepGraph::DependencySource::kAuthored));
    EXPECT_FALSE(g.has_dependency_source(readers[i], target, DepGraph::DependencySource::kDynamicReference));
    EXPECT_EQ(g.dependencies_of(readers[i]),
              keeps_an_edge ? std::vector<CellNodeId>{shared_dependency} : std::vector<CellNodeId>{});
    EXPECT_EQ(g.has_dynamic_dependencies(readers[i]), keeps_dynamic_edge);
  }
  EXPECT_EQ(g.dependents_of(shared_dependency).size(), 16U);
  EXPECT_EQ(g.source_edge_count(DepGraph::DependencySource::kAuthored), 17U);
  EXPECT_EQ(g.source_edge_count(DepGraph::DependencySource::kSpillFootprint), 1U);
  EXPECT_EQ(g.source_edge_count(DepGraph::DependencySource::kDynamicReference), 7U);
  EXPECT_EQ(g.node_count(), 19U);
}

TEST(DepGraph, SourceReplacementIsIdempotentAndRemovesDerivedOnlyEdges) {
  DepGraph g;
  const CellNodeId watcher = Make(0, 1, 0);
  const CellNodeId first = Make(0, 2, 0);
  const CellNodeId second = Make(0, 3, 0);
  const std::vector<DepGraph::Edge> desired = {{watcher, first}, {watcher, second}};
  EXPECT_EQ(g.replace_dependencies(DepGraph::DependencySource::kSpillFootprint, desired).added.size(), 2U);
  EXPECT_TRUE(g.replace_dependencies(DepGraph::DependencySource::kSpillFootprint, desired).added.empty());
  const auto delta = g.replace_dependencies(DepGraph::DependencySource::kSpillFootprint, {{watcher, second}});
  ASSERT_EQ(delta.removed.size(), 1U);
  const auto dependencies = g.dependencies_of(watcher);
  EXPECT_NE(std::find(dependencies.begin(), dependencies.end(), second), dependencies.end());
  EXPECT_EQ(std::find(dependencies.begin(), dependencies.end(), first), dependencies.end());
}

TEST(DepGraph, ClearAndRemoveNodeDropEveryProvenanceSource) {
  DepGraph g;
  const CellNodeId watcher = Make(0, 1, 0);
  const CellNodeId producer = Make(0, 2, 0);
  g.add_dependency(watcher, producer);
  g.replace_dependencies(DepGraph::DependencySource::kSpillFootprint, {{watcher, producer}});
  g.clear_dependencies_of(watcher);
  EXPECT_TRUE(g.empty());
  EXPECT_EQ(g.node_count(), 0U);

  g.replace_dependencies(DepGraph::DependencySource::kSpillFootprint, {{watcher, producer}});
  g.remove_node(producer);
  EXPECT_TRUE(g.empty());
  EXPECT_EQ(g.node_count(), 0U);
}

TEST(DepGraph, CrossSheetEdge) {
  DepGraph g;
  CellNodeId a = Make(0, 0, 0);  // Sheet1!A1
  CellNodeId b = Make(1, 0, 0);  // Sheet2!A1 (different sheet)
  g.add_dependency(a, b);

  EXPECT_EQ(g.dependencies_of(a), std::vector<CellNodeId>{b});
  EXPECT_EQ(g.dependents_of(b), std::vector<CellNodeId>{a});
  // The same row/col on a different sheet is *not* the same node.
  CellNodeId b_other_sheet = Make(2, 0, 0);
  EXPECT_TRUE(g.dependencies_of(b_other_sheet).empty());
  EXPECT_TRUE(g.dependents_of(b_other_sheet).empty());
}

TEST(DepGraph, ClearDependenciesOfDropsReverseEdges) {
  DepGraph g;
  CellNodeId a = Make(0, 0, 0);
  CellNodeId b = Make(0, 0, 1);
  CellNodeId c = Make(0, 0, 2);
  g.add_dependency(a, b);
  g.add_dependency(a, c);
  // Sanity.
  EXPECT_EQ(Sorted(g.dependencies_of(a)), Sorted({b, c}));
  EXPECT_EQ(g.dependents_of(b), std::vector<CellNodeId>{a});
  EXPECT_EQ(g.dependents_of(c), std::vector<CellNodeId>{a});

  g.clear_dependencies_of(a);

  // a's outgoing edges are gone.
  EXPECT_TRUE(g.dependencies_of(a).empty());
  // The reverse edges into b and c that pointed at a must also be gone.
  EXPECT_TRUE(g.dependents_of(b).empty());
  EXPECT_TRUE(g.dependents_of(c).empty());
}

TEST(DepGraph, ClearDependenciesPreservesIncomingEdges) {
  DepGraph g;
  CellNodeId a = Make(0, 0, 0);
  CellNodeId b = Make(0, 0, 1);
  CellNodeId c = Make(0, 0, 2);
  // c depends on a; a depends on b. Clearing a's deps should not drop the
  // edge c->a.
  g.add_dependency(a, b);
  g.add_dependency(c, a);

  g.clear_dependencies_of(a);

  EXPECT_TRUE(g.dependencies_of(a).empty());
  EXPECT_TRUE(g.dependents_of(b).empty());
  EXPECT_EQ(g.dependents_of(a), std::vector<CellNodeId>{c});
  EXPECT_EQ(g.dependencies_of(c), std::vector<CellNodeId>{a});
}

TEST(DepGraph, ClearSelfLoopRemovesTheNowEmptyReverseBucket) {
  DepGraph g;
  const CellNodeId a = Make(0, 0, 0);
  g.add_dependency(a, a);
  ASSERT_FALSE(g.empty());
  ASSERT_EQ(g.node_count(), 1u);

  g.clear_dependencies_of(a);

  EXPECT_TRUE(g.dependencies_of(a).empty());
  EXPECT_TRUE(g.dependents_of(a).empty());
  EXPECT_TRUE(g.empty());
  EXPECT_EQ(g.node_count(), 0u);
}

TEST(DepGraph, RemoveNodeDropsAllEdges) {
  DepGraph g;
  CellNodeId a = Make(0, 0, 0);
  CellNodeId b = Make(0, 0, 1);
  CellNodeId c = Make(0, 0, 2);
  // a -> b, c -> a, c -> b
  g.add_dependency(a, b);
  g.add_dependency(c, a);
  g.add_dependency(c, b);

  g.remove_node(a);

  EXPECT_TRUE(g.dependencies_of(a).empty());
  EXPECT_TRUE(g.dependents_of(a).empty());
  // Edges that did not touch a must still be there.
  EXPECT_EQ(g.dependencies_of(c), std::vector<CellNodeId>{b});
  EXPECT_EQ(g.dependents_of(b), std::vector<CellNodeId>{c});
}

TEST(DepGraph, RemoveNodeOnUnknown) {
  DepGraph g;
  // Should be a no-op rather than blowing up.
  g.remove_node(Make(7, 42, 9));
  EXPECT_TRUE(g.empty());
}

TEST(DepGraph, TarjanLinearChainReverseTopological) {
  // a -> b -> c. Tarjan emits leaves first, so the SCC containing `c`
  // must come before the SCC containing `b`, which must come before the
  // SCC containing `a`.
  DepGraph g;
  CellNodeId a = Make(0, 0, 0);
  CellNodeId b = Make(0, 0, 1);
  CellNodeId c = Make(0, 0, 2);
  g.add_dependency(a, b);
  g.add_dependency(b, c);

  auto sccs = Scc(g, {a, b, c});
  ASSERT_EQ(sccs.size(), 3u);
  for (const auto& comp : sccs) {
    EXPECT_EQ(comp.size(), 1u);
  }
  int idx_a = SccIndexOf(sccs, a);
  int idx_b = SccIndexOf(sccs, b);
  int idx_c = SccIndexOf(sccs, c);
  ASSERT_GE(idx_a, 0);
  ASSERT_GE(idx_b, 0);
  ASSERT_GE(idx_c, 0);
  EXPECT_LT(idx_c, idx_b);
  EXPECT_LT(idx_b, idx_a);
}

TEST(DepGraph, TarjanSubsetUsesOnlySelectedDirtyClosure) {
  // a -> b -> c -> d. Selecting b/c must not allocate or traverse the
  // unrelated endpoints; the induced subgraph preserves b -> c ordering.
  DepGraph g;
  CellNodeId a = Make(0, 0, 0);
  CellNodeId b = Make(0, 0, 1);
  CellNodeId c = Make(0, 0, 2);
  CellNodeId d = Make(0, 0, 3);
  g.add_dependency(a, b);
  g.add_dependency(b, c);
  g.add_dependency(c, d);

  const std::vector<CellNodeId> selected = {b, c};
  const auto sccs = Lists(g.tarjan_scc_subset(selected));
  ASSERT_EQ(sccs.size(), 2U);
  EXPECT_EQ(SccIndexOf(sccs, a), -1);
  EXPECT_EQ(SccIndexOf(sccs, d), -1);
  EXPECT_LT(SccIndexOf(sccs, c), SccIndexOf(sccs, b));
}

TEST(DepGraph, TarjanEmitsUnrelatedNodesInAddressOrder) {
  // Nodes with no edge between them are emitted in address order whatever
  // order they are supplied in, so two overlapping spill producers commit in the same order
  // on every run and standard library.
  std::vector<CellNodeId> expected;
  for (std::uint16_t sheet = 0; sheet < 2; ++sheet) {
    for (std::uint32_t row = 0; row < 8; ++row) {
      for (std::uint32_t col = 0; col < 8; ++col) {
        expected.push_back(Make(sheet, row, col));
      }
    }
  }
  const std::vector<CellNodeId> selected(expected.rbegin(), expected.rend());

  DepGraph g;
  std::vector<CellNodeId> emitted;
  for (const auto& component : g.tarjan_scc_subset(selected)) {
    ASSERT_EQ(component.size(), 1U);
    emitted.push_back(component[0]);
  }
  EXPECT_EQ(emitted, expected);
}

TEST(DepGraph, TarjanOrderIgnoresEdgeInsertionOrder) {
  // A1 reads C1 and A2, which share no edge. Whichever order the reads were
  // registered in, C1 (row 1) comes before A2 (row 2), and A1 comes last.
  const CellNodeId a1 = Make(0, 0, 0);
  const CellNodeId c1 = Make(0, 0, 2);
  const CellNodeId a2 = Make(0, 1, 0);
  for (const bool c1_first : {true, false}) {
    DepGraph g;
    g.add_dependency(a1, c1_first ? c1 : a2);
    g.add_dependency(a1, c1_first ? a2 : c1);
    const auto sccs = Scc(g, {a1, c1, a2});
    ASSERT_EQ(sccs.size(), 3u);
    EXPECT_EQ((std::vector<CellNodeId>{sccs[0][0], sccs[1][0], sccs[2][0]}), (std::vector<CellNodeId>{c1, a2, a1}))
        << c1_first;
  }
}

TEST(DepGraph, TarjanSelfLoopIsSingleton) {
  DepGraph g;
  CellNodeId a = Make(0, 0, 0);
  g.add_dependency(a, a);

  auto sccs = Scc(g, {a});
  ASSERT_EQ(sccs.size(), 1u);
  ASSERT_EQ(sccs[0].size(), 1u);
  EXPECT_EQ(sccs[0][0], a);

  // The self-loop is observable through `dependencies_of` so callers can
  // distinguish a singleton with a self-edge from one without.
  EXPECT_EQ(g.dependencies_of(a), std::vector<CellNodeId>{a});
  EXPECT_EQ(g.dependents_of(a), std::vector<CellNodeId>{a});
}

// The self-edge flag that lets a singleton skip its dependency lookup follows
// every way an edge enters or leaves the edge set, whatever its sources.
TEST(DepGraph, SelfEdgeFlagFollowsEveryEdgePath) {
  DepGraph g;
  const CellNodeId a = Make(0, 0, 0);
  const CellNodeId b = Make(0, 0, 1);
  const auto cyclic = [&g](CellNodeId node) { return is_cyclic_component(std::vector<CellNodeId>{node}, g); };
  g.add_dependency(a, b);
  EXPECT_FALSE(g.has_self_edges());
  EXPECT_FALSE(cyclic(a));

  g.add_dependency(a, a);
  EXPECT_TRUE(g.has_self_edges());
  EXPECT_TRUE(cyclic(a));
  EXPECT_FALSE(cyclic(b));
  g.replace_dynamic_dependencies(a, {a});
  g.clear_dynamic_dependencies_of(a);
  EXPECT_TRUE(cyclic(a)) << "the authored source still holds the edge";
  g.clear_dependencies_of(a);
  EXPECT_FALSE(g.has_self_edges());
  EXPECT_FALSE(cyclic(a));

  g.replace_dynamic_dependencies(a, {a, b});
  EXPECT_TRUE(cyclic(a));
  g.replace_dynamic_dependencies(a, {b});
  EXPECT_FALSE(g.has_self_edges());

  // One edge counts once, however many times or through however many sources it is added.
  g.add_dependency(b, b);
  g.add_dependency(b, b);
  g.replace_dynamic_dependencies(b, {b});
  g.add_dependency(a, a);
  g.clear_dependencies_of(a);
  EXPECT_TRUE(g.has_self_edges()) << "b's self-edge is still there";
  g.remove_node(b);
  EXPECT_FALSE(g.has_self_edges());

  g.add_dependency(a, a);
  g.clear();
  EXPECT_FALSE(g.has_self_edges());
}

TEST(DepGraph, TarjanSimpleCycleTwoNodes) {
  DepGraph g;
  CellNodeId a = Make(0, 0, 0);
  CellNodeId b = Make(0, 0, 1);
  g.add_dependency(a, b);
  g.add_dependency(b, a);

  auto sccs = Scc(g, {a, b});
  ASSERT_EQ(sccs.size(), 1u);
  EXPECT_EQ(Sorted(sccs[0]), Sorted({a, b}));
}

TEST(DepGraph, TarjanLargerCycle) {
  // a -> b -> c -> a, and an extra acyclic edge d -> a so there is a
  // distinct second SCC at depth 0.
  DepGraph g;
  CellNodeId a = Make(0, 0, 0);
  CellNodeId b = Make(0, 0, 1);
  CellNodeId c = Make(0, 0, 2);
  CellNodeId d = Make(0, 0, 3);
  g.add_dependency(a, b);
  g.add_dependency(b, c);
  g.add_dependency(c, a);
  g.add_dependency(d, a);

  auto sccs = Scc(g, {a, b, c, d});
  ASSERT_EQ(sccs.size(), 2u);

  // Find the cycle SCC (3 members) and the singleton.
  std::vector<CellNodeId> cycle;
  std::vector<CellNodeId> singleton;
  for (const auto& comp : sccs) {
    if (comp.size() == 3u) {
      cycle = comp;
    } else if (comp.size() == 1u) {
      singleton = comp;
    }
  }
  EXPECT_EQ(Sorted(cycle), Sorted({a, b, c}));
  ASSERT_EQ(singleton.size(), 1u);
  EXPECT_EQ(singleton[0], d);

  // The singleton {d} reads into the cycle, so the cycle's SCC must come
  // first in reverse-topological order.
  int cycle_idx = SccIndexOf(sccs, a);
  int singleton_idx = SccIndexOf(sccs, d);
  ASSERT_GE(cycle_idx, 0);
  ASSERT_GE(singleton_idx, 0);
  EXPECT_LT(cycle_idx, singleton_idx);
}

TEST(DepGraph, TarjanTwoIndependentSccs) {
  // Two disjoint cycles. Order of the two SCCs relative to each other is
  // unspecified; we just check that there are two of size 2.
  DepGraph g;
  CellNodeId a = Make(0, 0, 0);
  CellNodeId b = Make(0, 0, 1);
  CellNodeId c = Make(1, 0, 0);
  CellNodeId d = Make(1, 0, 1);
  g.add_dependency(a, b);
  g.add_dependency(b, a);
  g.add_dependency(c, d);
  g.add_dependency(d, c);

  auto sccs = Scc(g, {a, b, c, d});
  ASSERT_EQ(sccs.size(), 2u);
  for (const auto& comp : sccs) {
    EXPECT_EQ(comp.size(), 2u);
  }
}

TEST(DepGraph, FanoutDependentsAllPresent) {
  // Many dependents of a single node — verifies dependents_of returns
  // exactly the registered set without duplicates.
  DepGraph g;
  CellNodeId hub = Make(0, 0, 0);
  constexpr std::uint32_t kFanout = 256;

  std::unordered_set<std::uint32_t> expected_cols;
  for (std::uint32_t i = 1; i <= kFanout; ++i) {
    g.add_dependency(Make(0, 1, i), hub);
    expected_cols.insert(i);
  }
  // Idempotent re-registration.
  for (std::uint32_t i = 1; i <= kFanout; ++i) {
    g.add_dependency(Make(0, 1, i), hub);
  }

  std::vector<CellNodeId> dependents = g.dependents_of(hub);
  EXPECT_EQ(dependents.size(), kFanout);

  std::unordered_set<std::uint32_t> got_cols;
  for (CellNodeId d : dependents) {
    EXPECT_EQ(d.sheet_id, 0u);
    EXPECT_EQ(d.row, 1u);
    got_cols.insert(d.col);
  }
  EXPECT_EQ(got_cols, expected_cols);
}

TEST(DepGraph, NodeIdEqualityAndHash) {
  CellNodeId a = Make(3, 4, 5);
  CellNodeId b = Make(3, 4, 5);
  CellNodeId c = Make(3, 4, 6);
  EXPECT_EQ(a, b);
  EXPECT_NE(a, c);
  CellNodeIdHash h;
  EXPECT_EQ(h(a), h(b));
  EXPECT_NE(h(a), h(c));
  // Every cell of a dense grid hashes distinctly.
  std::unordered_set<std::size_t> hashes;
  for (std::uint32_t row = 0; row < 300U; ++row) {
    for (std::uint32_t col = 0; col < 300U; ++col) {
      hashes.insert(h(Make(0, row, col)));
    }
  }
  EXPECT_EQ(hashes.size(), 300U * 300U);
}

TEST(DepGraph, RekeyCellsMovesEdgesAndKeepsStaticProvenance) {
  DepGraph g;
  const CellNodeId a1 = Make(0, 0, 0);
  const CellNodeId a3 = Make(0, 2, 0);
  const CellNodeId c5 = Make(0, 4, 2);
  const CellNodeId other = Make(1, 0, 1);
  const CellNodeId producer = Make(0, 9, 0);
  const CellNodeId watcher = Make(0, 1, 3);
  g.add_dependency(c5, a3);
  g.add_dependency(c5, a1);
  g.add_dependency(a3, a1);
  g.add_dependency(other, a3);
  g.add_dependency(c5, c5);
  g.replace_dependencies(DepGraph::DependencySource::kSpillFootprint, {{watcher, producer}});
  g.replace_dynamic_dependencies(other, {c5});
  const std::size_t nodes = g.node_count();

  const RowShift shift{2, 1};
  const CellRelocation relocation{0, &ApplyRowShift, &shift};
  g.rekey_cells(relocation, g.scan_relocation(relocation).moved);

  const CellNodeId a3_new = Make(0, 3, 0);
  const CellNodeId c5_new = Make(0, 5, 2);
  const CellNodeId producer_new = Make(0, 10, 0);
  EXPECT_EQ(g.node_count(), nodes);
  EXPECT_EQ(g.dependencies_of(c5_new), (std::vector<CellNodeId>{a3_new, a1, c5_new}));
  EXPECT_EQ(Sorted(g.dependents_of(a1)), Sorted({a3_new, c5_new}));
  EXPECT_EQ(Sorted(g.dependents_of(a3_new)), Sorted({c5_new, other}));
  EXPECT_TRUE(g.dependencies_of(c5).empty());
  EXPECT_TRUE(g.dependents_of(a3).empty());
  EXPECT_EQ(g.dependencies_of(other), std::vector<CellNodeId>{a3_new});
  EXPECT_FALSE(g.has_dynamic_dependencies(other));
  EXPECT_TRUE(g.has_dependency_source(watcher, producer_new, DepGraph::DependencySource::kSpillFootprint));
  EXPECT_EQ(g.source_edge_count(DepGraph::DependencySource::kSpillFootprint), 1U);
  EXPECT_EQ(g.source_edge_count(DepGraph::DependencySource::kDynamicReference), 0U);
  EXPECT_TRUE(g.has_dependency_source(c5_new, c5_new, DepGraph::DependencySource::kAuthored));
}

TEST(DepGraph, RekeyCellsMovesOntoAnotherMovedCellsOldKey) {
  DepGraph g;
  const CellNodeId b2 = Make(0, 1, 1);
  const CellNodeId b3 = Make(0, 2, 1);
  const CellNodeId b4 = Make(0, 3, 1);
  g.add_dependency(b4, b3);
  g.add_dependency(b3, b2);
  const std::uint64_t revision = g.revision();

  const RowShift shift{1, -1};
  const CellRelocation relocation{0, &ApplyRowShift, &shift};
  g.rekey_cells(relocation, g.scan_relocation(relocation).moved);

  const CellNodeId b1 = Make(0, 0, 1);
  EXPECT_GT(g.revision(), revision);
  EXPECT_EQ(g.node_count(), 3U);
  EXPECT_EQ(g.dependencies_of(b3), std::vector<CellNodeId>{b2});
  EXPECT_EQ(g.dependencies_of(b2), std::vector<CellNodeId>{b1});
  EXPECT_TRUE(g.dependencies_of(b4).empty());
  EXPECT_EQ(g.dependents_of(b1), std::vector<CellNodeId>{b2});
  EXPECT_EQ(g.dependents_of(b2), std::vector<CellNodeId>{b3});
  EXPECT_TRUE(g.dependents_of(b3).empty());
  EXPECT_EQ(Lists(g.tarjan_scc_subset({b1, b2, b3})).size(), 3U);
}

TEST(DepGraph, RekeyCellsLeavesOtherSheetsAndUnmovedRowsAlone) {
  DepGraph g;
  const CellNodeId stay = Make(0, 0, 0);
  const CellNodeId far = Make(2, 50, 0);
  g.add_dependency(far, stay);
  const std::uint64_t revision = g.revision();

  const RowShift shift{10, 5};
  const CellRelocation relocation{0, &ApplyRowShift, &shift};
  g.rekey_cells(relocation, g.scan_relocation(relocation).moved);

  EXPECT_EQ(g.revision(), revision);
  EXPECT_EQ(g.dependencies_of(far), std::vector<CellNodeId>{stay});
}

TEST(DepGraph, NoImplicitEdgesWithoutRangeIndex) {
  DepGraph g;
  const CellNodeId member = Make(0, 4, 0);
  const CellNodeId stored = Make(0, 9, 9);
  g.seed_formula_members(0, {member});
  g.add_dependency(range_node(0), stored);
  EXPECT_TRUE(g.is_formula_member(member));
  EXPECT_EQ(g.dependencies_of(range_node(0)), std::vector<CellNodeId>{stored});
  EXPECT_TRUE(g.dependents_of(member).empty());
}

TEST(DepGraph, RangeNodeReadsMembersInsideItsRectangle) {
  RangeDepIndex index;
  DepGraph g;
  g.attach_range_index(&index);
  const CellNodeId watcher = Make(0, 0, 5);
  // Rows 2..6 of columns B:C.
  const RangeDepIndex::AddResult added = index.add(watcher, CellRangeDependency{0U, 2U, 6U, 1U, 2U});
  const CellNodeId node = range_node(added.range_id);
  g.add_dependency(watcher, node);
  const CellNodeId reader = Make(0, 20, 0);
  const CellNodeId b3 = Make(0, 2, 1);
  const CellNodeId b7 = Make(0, 6, 1);
  const CellNodeId c4 = Make(0, 3, 2);
  g.add_dependency(reader, b3);
  g.seed_formula_members(0, {Make(0, 1, 1), b3, b7, Make(0, 7, 1), Make(0, 0, 2), c4, Make(0, 4, 3), watcher});

  // Column-major address order, bounded by the rectangle on both axes.
  EXPECT_EQ(g.dependencies_of(node), (std::vector<CellNodeId>{b3, b7, c4}));
  for (const DepGraph::OutEdge edge : g.dependencies(node)) {
    EXPECT_EQ(edge.sources, static_cast<std::uint8_t>(DepGraph::DependencySource::kAuthored));
  }
  // Stored readers first, then the covering rectangles.
  EXPECT_EQ(g.dependents_of(b3), (std::vector<CellNodeId>{reader, node}));
  EXPECT_EQ(g.dependents_of(c4), std::vector<CellNodeId>{node});
  EXPECT_TRUE(g.dependents_of(Make(0, 7, 1)).empty());
  // A literal inside the rectangle is not a member: the range table reaches its watchers instead.
  EXPECT_TRUE(g.dependents_of(Make(0, 4, 1)).empty());

  const std::uint64_t before_add = g.revision();
  g.add_formula_member(Make(0, 4, 1));
  EXPECT_GT(g.revision(), before_add);
  EXPECT_EQ(g.dependencies_of(node), (std::vector<CellNodeId>{b3, Make(0, 4, 1), b7, c4}));
  const std::uint64_t before_repeat = g.revision();
  g.add_formula_member(Make(0, 4, 1));
  EXPECT_EQ(g.revision(), before_repeat);
  g.remove_formula_member(b7);
  EXPECT_GT(g.revision(), before_repeat);
  EXPECT_EQ(g.dependencies_of(node), (std::vector<CellNodeId>{b3, Make(0, 4, 1), c4}));

  // A released id reads nothing, though a stale range node may still be queued.
  (void)index.erase_owner(watcher);
  EXPECT_TRUE(g.dependencies(node).empty());
}

TEST(DepGraph, CycleCheckWalksMembersWithoutRecords) {
  constexpr std::uint32_t kMembers = 64U;
  RangeDepIndex index;
  DepGraph g;
  g.attach_range_index(&index);
  const CellNodeId watcher = Make(0, 0, 5);
  const RangeDepIndex::AddResult added = index.add(watcher, CellRangeDependency{0U, 0U, kMembers - 1U, 1U, 1U});
  g.add_dependency(watcher, range_node(added.range_id));
  std::vector<CellNodeId> members;
  for (std::uint32_t row = 0U; row < kMembers; ++row) {
    members.push_back(Make(0, row, 1));
  }
  g.seed_formula_members(0, members);

  // Only the watcher and the range node have records; the walk still reaches every member.
  std::uint64_t visited = 0U;
  EXPECT_FALSE(g.has_cycle(&visited));
  EXPECT_EQ(visited, kMembers + 2U);

  // A member that reads the watcher closes a cycle through the range node.
  g.add_dependency(members.back(), watcher);
  visited = 0U;
  EXPECT_TRUE(g.has_cycle(&visited));
}

// A range node's layer counts the formulas of its rectangle: totals over one growing range follow the whole chain.
TEST(DepGraph, ComponentsFollowTheDeepestMemberOfARange) {
  constexpr std::uint32_t kRows = 40U;
  RangeDepIndex index;
  DepGraph g;
  g.attach_range_index(&index);
  std::vector<CellNodeId> members;
  std::vector<CellNodeId> selected;
  for (std::uint32_t row = 0U; row < kRows; ++row) {
    members.push_back(Make(0, row, 1));
    selected.push_back(members.back());
    if (row > 0U) {
      g.add_dependency(members[row], members[row - 1U]);
    }
  }
  for (std::uint32_t row = 0U; row < kRows; ++row) {
    const CellNodeId total = Make(0, row, 2);
    const RangeDepIndex::AddResult added = index.add(total, CellRangeDependency{0U, 0U, row, 1U, 1U});
    g.add_dependency(total, range_node(added.range_id));
    selected.push_back(total);
    selected.push_back(range_node(added.range_id));
  }
  g.seed_formula_members(0, members);

  // Member r sits in layer r, its range node in r + 1 and the total in r + 2; a layer runs in address order.
  std::vector<CellNodeId> order;
  for (const auto& component : g.tarjan_scc_subset(selected)) {
    ASSERT_EQ(component.size(), 1U);
    if (!is_range_node(component[0])) {
      order.push_back(component[0]);
    }
  }
  std::vector<CellNodeId> expected;
  for (std::uint32_t layer = 0U; layer < kRows + 2U; ++layer) {
    // Rows of column C come first: they sit above the member of the same layer.
    if (layer >= 2U) {
      expected.push_back(Make(0, layer - 2U, 2));
    }
    if (layer < kRows) {
      expected.push_back(Make(0, layer, 1));
    }
  }
  EXPECT_EQ(order, expected);
}

// Readers stay in insertion order whichever of them are removed and added back.
TEST(DepGraph, ReadersKeepTheirOrderThroughRemovals) {
  constexpr std::uint32_t kReaders = 40U;
  const CellNodeId shared = Make(0, 0, 0);
  // Which reader each step removes, and whether it is added back at the end.
  const auto first_up = [](std::uint32_t step) { return step; };
  const auto last_down = [](std::uint32_t step) { return kReaders - 1U - step; };
  const auto scattered = [](std::uint32_t step) { return (step * 17U + 5U) % kReaders; };
  for (const bool refill : {false, true}) {
    for (const auto& pick :
         {std::function<std::uint32_t(std::uint32_t)>(first_up), std::function<std::uint32_t(std::uint32_t)>(last_down),
          std::function<std::uint32_t(std::uint32_t)>(scattered)}) {
      DepGraph graph;
      std::vector<CellNodeId> expected;
      for (std::uint32_t i = 0; i < kReaders; ++i) {
        expected.push_back(Make(0, i, 1));
        graph.add_dependency(expected.back(), shared);
      }
      for (std::uint32_t step = 0; step < kReaders; ++step) {
        const CellNodeId reader = Make(0, pick(step), 1);
        graph.clear_dependencies_of(reader);
        expected.erase(std::find(expected.begin(), expected.end(), reader));
        if (refill) {
          graph.add_dependency(reader, shared);
          expected.push_back(reader);
        }
        ASSERT_EQ(graph.dependents_of(shared), expected) << step;
      }
      EXPECT_EQ(graph.node_count(), refill ? kReaders + 1U : 0U);
    }
  }
}

}  // namespace
}  // namespace formulon::eval
