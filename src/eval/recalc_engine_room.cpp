//
// The heap questions of `RecalcEngine`, asked before a pass changes anything: whether the lists that follow the
// number of evaluated cells fit.

#include <cstddef>
#include <cstdint>
#include <vector>

#include "eval/cell_evaluator.h"
#include "eval/dep_graph.h"
#include "eval/dirty_set.h"
#include "eval/layer_worker_pool.h"
#include "eval/recalc_engine.h"
#include "utils/dense_key_index.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/heap_budget.h"
#include "utils/rect_iterator.h"
#include "value.h"

namespace formulon::eval {
namespace {

// Counts the nodes a walk reaches, and asks the heap before its own table grows.
class CountingWalk {
 public:
  void push(CellNodeId node) {
    const std::uint64_t key = cell_node_key(node);
    if (!room_ || seen_.find(key) != DenseKeyIndex::kAbsent) {
      return;
    }
    if (const HeapBlocks grown = seen_.next_key_blocks(); !grown.empty()) {
      room_ = check_heap(grown);
      if (!room_) {
        return;
      }
    }
    seen_.intern(key);
  }

  /// Pushes what `push_neighbours` finds from every node pushed so far and later; returns how many were reached.
  template <typename PushNeighbours>
  Expected<std::size_t, Error> run(PushNeighbours&& push_neighbours) {
    for (std::uint32_t id = 0; room_ && id < seen_.size(); ++id) {
      push_neighbours(cell_node_from_key(seen_.key(id)));
    }
    if (!room_) {
      return room_.error();
    }
    return seen_.size();
  }

 private:
  DenseKeyIndex seen_;
  Expected<void, Error> room_ = Expected<void, Error>::Ok();
};

// The search for components holds more than the evaluation that follows it keeps per cell.
Expected<void, Error> check_room_for_nodes(const DirtySet& dirty, std::size_t nodes, bool parallel) {
  const HeapBlocks marks = dirty.blocks_for_marks(nodes);
  HeapBlocks search = DepGraph::blocks_for_components(nodes);
  search.add(marks);
  Expected<void, Error> room = check_heap(search);
  if (!room || !parallel) {
    return room;
  }
  // In place of the search, the scheduler keeps the node list and components, each node's component, the layered
  // graph of components with one successor each, and every result of a layer, which one layer may hold all of.
  constexpr std::uint64_t kBlockOverhead = 2U * sizeof(void*);
  const std::uint64_t n = nodes;
  HeapBlocks layers = marks;
  layers.add(n * (2U * sizeof(CellNodeId) + sizeof(std::size_t)));
  layers.add(n * (sizeof(CellNodeId) + 6U * sizeof(void*)));
  layers.add(n * (sizeof(std::vector<std::size_t>) + kBlockOverhead + 4U * sizeof(std::size_t)));
  layers.add(n * sizeof(detail::SccOutcome));
  layers.add(n * (sizeof(StagedPlacement) + kBlockOverhead + sizeof(Value)));
  return check_heap(layers);
}

}  // namespace

Expected<void, Error> RecalcEngine::check_room_for_pass_locked(std::size_t formulas, bool whole, bool parallel) const {
  const std::size_t ranges = graph_.record_count() - graph_.node_count();
  Expected<void, Error> room = check_room_for_nodes(dirty_, formulas + ranges + dirty_.size(), parallel);
  if (room || whole) {
    return room;
  }
  CountingWalk walk;
  const auto push = [&walk](CellNodeId cell) { walk.push(cell); };
  dirty_.for_each(push);
  volatile_reads_.for_each(push);
  const Expected<std::size_t, Error> reached = walk.run([&](CellNodeId cell) {
    for (const CellNodeId dependent : graph_.dependents(cell)) {
      walk.push(dependent);
    }
  });
  if (!reached) {
    return reached.error();
  }
  return check_room_for_nodes(dirty_, reached.value(), parallel);
}

Expected<void, Error> RecalcEngine::check_room_for_viewport_locked(const SheetCellRange& viewport) const {
  const auto check = [this](std::size_t nodes) {
    HeapBlocks blocks = DepGraph::blocks_for_components(nodes);
    blocks.add(dirty_.blocks_for_marks(dirty_.size() + nodes));
    blocks.add(std::uint64_t{2U} * nodes * sizeof(CellNodeId));  // the closure's queue
    return check_heap(blocks);
  };
  const utils::RectRange rect(viewport.first_row, viewport.first_col, viewport.last_row, viewport.last_col);
  Expected<void, Error> room = check(graph_.record_count() + static_cast<std::size_t>(rect.size()));
  if (room) {
    return room;
  }
  CountingWalk walk;
  for (const auto [row, col] : rect) {
    walk.push(CellNodeId{viewport.sheet_id, row, col});
  }
  const Expected<std::size_t, Error> reached = walk.run([&](CellNodeId cell) {
    for (const DepGraph::OutEdge& edge : graph_.dependencies(cell)) {
      walk.push(edge.node);
    }
  });
  if (!reached) {
    return reached.error();
  }
  return check(reached.value());
}

}  // namespace formulon::eval
