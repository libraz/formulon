//
// The graph algorithms of `DepGraph`: cycle detection, strongly connected
// components over a node subset (iterative Tarjan), their canonical
// evaluation order, and the sorted cell-id helpers those orders use.

#include <algorithm>
#include <cassert>
#include <cstddef>
#include <cstdint>
#include <functional>
#include <unordered_map>
#include <utility>
#include <vector>

#include "eval/dep_graph.h"
#include "utils/dense_key_index.h"
#include "utils/index_sort.h"

namespace formulon::eval {
namespace {

using OutEdge = DepGraph::OutEdge;

// A node as one integer ordered as CellNodeIdOrder orders nodes: a cell's column fits 16 bits, a range node's is 0.
std::uint64_t order_key(CellNodeId node) noexcept {
  assert(node.col <= 0xFFFFU);
  return (static_cast<std::uint64_t>(node.sheet_id) << 48U) | (static_cast<std::uint64_t>(node.row) << 16U) | node.col;
}

// Sorts `cells` into CellNodeIdOrder through their order keys; `unique` also drops repeated cells.
void sort_by_order_key(std::vector<CellNodeId>& cells, bool unique) {
  // Most components are one cell; skip the key buffer for them.
  if (cells.size() < 2U) {
    return;
  }
  std::vector<std::uint64_t> keys(cells.size());
  for (std::size_t i = 0; i < cells.size(); ++i) {
    keys[i] = order_key(cells[i]);
  }
  sort_ascending(keys);
  if (unique) {
    keys.erase(std::unique(keys.begin(), keys.end()), keys.end());
  }
  cells.resize(keys.size());
  for (std::size_t i = 0; i < keys.size(); ++i) {
    cells[i] = CellNodeId{static_cast<std::uint16_t>(keys[i] >> 48U), static_cast<std::uint32_t>(keys[i] >> 16U),
                          static_cast<std::uint32_t>(keys[i] & 0xFFFFU)};
  }
}

// Numbers a graph walk's nodes 0..size()-1 in insertion order, so per-node walk state lives in flat vectors.
// Nodes key by `cell_node_key`, so vertically adjacent cells share a block.
class DenseNodeIndex {
 public:
  static constexpr std::uint32_t kAbsent = DenseKeyIndex::kAbsent;

  explicit DenseNodeIndex(std::size_t max_nodes) : index_(max_nodes) {}

  /// The id of `node`, numbering it next when new.
  std::uint32_t intern(CellNodeId node) { return index_.intern(cell_node_key(node)); }

  /// The id of `node`, or `kAbsent`.
  std::uint32_t find(CellNodeId node) const { return index_.find(cell_node_key(node)); }

  CellNodeId node(std::uint32_t id) const { return cell_node_from_key(index_.key(id)); }
  std::size_t size() const noexcept { return index_.size(); }

 private:
  DenseKeyIndex index_;
};

}  // namespace

void sort_cell_ids(std::vector<CellNodeId>& cells) {
  // An integer sort: the recalc paths sort large dirty sets, and equal ids are identical, so stability is moot.
  sort_by_order_key(cells, false);
}

void sort_unique_cell_ids(std::vector<CellNodeId>& cells) {
  sort_by_order_key(cells, true);
}

bool sorted_cells_contain(const std::vector<CellNodeId>& cells, CellNodeId cell) {
  return std::binary_search(cells.begin(), cells.end(), cell, CellNodeIdOrder{});
}

bool is_cyclic_component(ComponentCells component, const DepGraph& graph) noexcept {
  if (component.size() != 1U) {
    return component.size() > 1U;
  }
  if (!graph.has_self_edges()) {
    return false;
  }
  const CellNodeId only = component.front();
  for (const OutEdge edge : graph.dependencies(only)) {
    if (edge.node == only) {
      return true;
    }
  }
  return false;
}

std::vector<std::vector<std::size_t>> component_layers(const ComponentList& components, const DepGraph& graph) {
  const std::size_t count = components.size();
  std::unordered_map<CellNodeId, std::size_t, CellNodeIdHash> component_of;
  component_of.reserve(components.member_count());
  for (std::size_t i = 0; i < count; ++i) {
    for (const CellNodeId member : components[i]) {
      component_of.emplace(member, i);
    }
  }
  // One entry per edge, counted the same on both ends, so edges that join the same two components need no merging.
  std::vector<std::vector<std::size_t>> readers(count);
  std::vector<std::size_t> pending(count, 0U);
  std::vector<std::size_t> layer;
  for (std::size_t i = 0; i < count; ++i) {
    for (const CellNodeId member : components[i]) {
      for (const OutEdge& edge : graph.dependencies(member)) {
        const auto read = component_of.find(edge.node);
        if (read != component_of.end() && read->second != i) {
          readers[read->second].push_back(i);
          ++pending[i];
        }
      }
    }
    if (pending[i] == 0U) {
      layer.push_back(i);
    }
  }
  std::vector<std::vector<std::size_t>> layers;
  while (!layer.empty()) {
    sort_by_index(layer, std::less<std::size_t>{});
    std::vector<std::size_t> next;
    for (const std::size_t i : layer) {
      for (const std::size_t reader : readers[i]) {
        if (--pending[reader] == 0U) {
          next.push_back(reader);
        }
      }
    }
    layers.push_back(std::move(layer));
    layer = std::move(next);
  }
  return layers;
}

std::vector<CellNodeId> cells_of_component(ComponentCells component) {
  std::vector<CellNodeId> cells;
  cells.reserve(component.size());
  for (const CellNodeId node : component) {
    if (!is_range_node(node)) {
      cells.push_back(node);
    }
  }
  return cells;
}

std::size_t DepGraph::reachable_nodes() const noexcept {
  std::size_t reachable = nodes_.size();
  for (const FormulaMembers& sheet : formula_members_) {
    reachable += sheet.cells.size();
  }
  return reachable;
}

Expected<void, Error> DepGraph::check_room_for_cycle_walk() const {
  HeapBlocks blocks = DenseKeyIndex::blocks_for(reachable_nodes());
  blocks.add(reachable_nodes());  // the colours
  return check_heap(blocks);
}

HeapBlocks DepGraph::blocks_for_components(std::size_t nodes) {
  // Per node, what `tarjan_scc_subset` and `canonical_component_order` hold at once beside the index: the visits; the
  // node list and both component lists; the frames and two lists of fronts; nine lists of ids and offsets. One stored
  // edge per node is counted.
  HeapBlocks blocks = DenseKeyIndex::blocks_for(nodes);
  const std::uint64_t n = nodes;
  blocks.add(n * 4U * sizeof(std::uint32_t));
  for (int list = 0; list < 3; ++list) {
    blocks.add(n * sizeof(CellNodeId));
    blocks.add(n * sizeof(std::uint64_t));
    blocks.add(n * 3U * sizeof(std::size_t));
  }
  blocks.add(n * (sizeof(CellNodeId) + 5U * sizeof(void*)));  // the set: a chained entry and its bucket
  return blocks;
}

bool DepGraph::has_cycle(std::uint64_t* visited) const {
  // Iterative three-colour DFS over the dependency edges; an edge into a node
  // still on the path closes a cycle. Every node that reads something has a
  // record, so rooting a walk at each record visits every node on a cycle.
  enum : std::uint8_t { kOnPath = 1U, kDone = 2U };
  const std::size_t reachable = reachable_nodes();
  DenseNodeIndex index(reachable);
  std::vector<std::uint8_t> colour;
  colour.reserve(reachable);
  // Interns `node`; whether it was unseen before this call.
  const auto reach = [&](CellNodeId node, std::uint32_t* id) {
    *id = index.intern(node);
    if (*id == colour.size()) {
      colour.push_back(kOnPath);
      return true;
    }
    return false;
  };
  struct Frame {
    DependencyList::iterator next;
    DependencyList::iterator end;
    std::uint32_t id;
  };
  const auto frame_of = [this](CellNodeId node, std::uint32_t id) {
    const DependencyList adjacency = dependencies(node);
    return Frame{adjacency.begin(), adjacency.end(), id};
  };
  std::vector<Frame> frames;
  bool cyclic = false;
  for (const auto& root : nodes_) {
    std::uint32_t root_id = 0U;
    if (!reach(root.first, &root_id)) {
      continue;
    }
    frames.push_back(frame_of(root.first, root_id));
    while (!frames.empty()) {
      Frame& top = frames.back();
      if (top.next == top.end) {
        colour[top.id] = kDone;
        frames.pop_back();
        continue;
      }
      const CellNodeId next = (*top.next).node;
      ++top.next;
      std::uint32_t next_id = 0U;
      if (!reach(next, &next_id)) {
        cyclic = cyclic || colour[next_id] == kOnPath;
        continue;
      }
      frames.push_back(frame_of(next, next_id));
    }
  }
  *visited += static_cast<std::uint64_t>(colour.size());
  return cyclic;
}

#ifndef NDEBUG
namespace {

// The per-edge-probe Tarjan the dense-adjacency walk replaced; Debug builds check that both give the same
// components in the same order with the same layers, before canonical ordering.
void ReferenceComponents(const DepGraph& graph, const std::vector<CellNodeId>& nodes, ComponentList* out,
                         std::vector<std::uint32_t>* out_layers) {
  // Every subset node is numbered up front, so one probe per edge answers both
  // "in the subset" and "already visited".
  DenseNodeIndex index(nodes.size());
  for (const CellNodeId node : nodes) {
    index.intern(node);
  }
  constexpr std::uint32_t kUnvisited = UINT32_MAX;
  struct Visit {
    std::uint32_t index = kUnvisited;
    std::uint32_t lowlink = 0U;
    std::uint32_t component = 0U;
    bool on_stack = false;
    DependencyList adjacency;
  };
  std::vector<Visit> visits(index.size());

  // Tarjan's S, by dense id.
  std::vector<std::uint32_t> dfs_component_stack;
  dfs_component_stack.reserve(nodes.size());

  // Frame for the explicit stack: the node's dense id and the next position
  // in its dependency list.
  struct Frame {
    std::uint32_t id;
    DependencyList::iterator next;
  };
  std::vector<Frame> frames;
  frames.reserve(nodes.size());

  ComponentList sccs;
  sccs.reserve(nodes.size(), nodes.size());
  std::vector<std::uint32_t> layers;
  std::vector<CellNodeId> component;
  std::vector<std::uint32_t> closing;
  std::uint32_t next_index = 0U;
  const auto discover = [&](std::uint32_t id) {
    Visit& visit = visits[id];
    visit = Visit{next_index, next_index, 0U, true, graph.dependencies(index.node(id))};
    ++next_index;
    dfs_component_stack.push_back(id);
    frames.push_back(Frame{id, visit.adjacency.begin()});
  };

  for (std::uint32_t root = 0U; root < index.size(); ++root) {
    if (visits[root].index != kUnvisited) {
      continue;
    }
    discover(root);

    while (!frames.empty()) {
      Frame& top = frames.back();
      Visit& top_visit = visits[top.id];
      if (top.next != top_visit.adjacency.end()) {
        const std::uint32_t neighbor = index.find((*top.next).node);
        ++top.next;
        if (neighbor == DenseNodeIndex::kAbsent) {
          continue;
        }
        const Visit& seen = visits[neighbor];
        if (seen.index != kUnvisited) {
          // Back edge into an ancestor still on the component stack tightens
          // the lowlink; an edge into a closed SCC is ignored.
          if (seen.on_stack && seen.index < top_visit.lowlink) {
            top_visit.lowlink = seen.index;
          }
        } else {
          // Tree edge: descend. `top` is not used past this push.
          discover(neighbor);
        }
      } else {
        // All neighbors processed: maybe close the SCC rooted at this
        // node, then pop the frame and propagate the lowlink to the
        // parent.
        const std::uint32_t finished = top.id;
        const Visit& finished_visit = top_visit;
        frames.pop_back();

        if (finished_visit.lowlink == finished_visit.index) {
          // Root of an SCC — pop everything down to `finished`.
          const auto component_index = static_cast<std::uint32_t>(sccs.size());
          component.clear();
          closing.clear();
          while (true) {
            const std::uint32_t popped = dfs_component_stack.back();
            dfs_component_stack.pop_back();
            visits[popped].on_stack = false;
            visits[popped].component = component_index;
            component.push_back(index.node(popped));
            closing.push_back(popped);
            if (popped == finished) {
              break;
            }
          }
          // Every subset dependency of a closing member is already visited and, unless in this component, closed.
          std::uint32_t layer = 0U;
          for (const std::uint32_t member : closing) {
            for (const OutEdge edge : visits[member].adjacency) {
              const std::uint32_t dep = index.find(edge.node);
              if (dep != DenseNodeIndex::kAbsent && visits[dep].component != component_index) {
                layer = std::max(layer, layers[visits[dep].component] + 1U);
              }
            }
          }
          layers.push_back(layer);
          // Pop order follows the DFS, which starts from whatever order the
          // hash containers enumerated the graph in — that order differs
          // between standard-library implementations. Members of a cyclic
          // component are committed in this order by the Gauss-Seidel
          // iterative solver, and a tautological cycle (`A1=B1+1`,
          // `B1=A1-1`) settles on a different pair depending on which
          // member goes first, so the order has to be pinned. Address order
          // also matches Excel's top-left-first calculation chain.
          sort_cell_ids(component);
          sccs.push_back(component);
        }

        if (!frames.empty() && finished_visit.lowlink < visits[frames.back().id].lowlink) {
          visits[frames.back().id].lowlink = finished_visit.lowlink;
        }
      }
    }
  }

  *out = std::move(sccs);
  *out_layers = std::move(layers);
}

bool SameComponents(const ComponentList& a, const ComponentList& b) {
  if (a.size() != b.size() || a.member_count() != b.member_count()) {
    return false;
  }
  for (std::size_t i = 0; i < a.size(); ++i) {
    const ComponentCells x = a[i];
    const ComponentCells y = b[i];
    if (x.size() != y.size() || !std::equal(x.begin(), x.end(), y.begin())) {
      return false;
    }
  }
  return true;
}

}  // namespace
#endif

ComponentList DepGraph::tarjan_scc_subset(const std::vector<CellNodeId>& nodes) const {
  // Iterative Tarjan, so deep dependency chains do not blow the WASM stack. A node's index is its DFS
  // discovery order, its lowlink the smallest index it reaches through tree edges and back edges into nodes
  // still on `dfs_component_stack`; a finished node whose lowlink equals its index closes an SCC, popped
  // down to that node. `frames` stands in for the recursion, each holding the next edge position to resume.

  // Every subset node is numbered up front, then each cell node's stored dependencies are resolved to dense
  // ids once: cell `id` reads targets[first[id] .. first[id + 1]), in adjacency order, edges leaving the
  // subset dropped, so the arrays never outgrow the stored edges. A range node's edges are the formula
  // members of its rectangle, generated rather than stored, so they stay a walk probed edge by edge, and
  // overlapping rectangles are never expanded.
  DenseNodeIndex index(nodes.size());
  for (const CellNodeId node : nodes) {
    index.intern(node);
  }
  const auto count = static_cast<std::uint32_t>(index.size());
  std::vector<std::uint32_t> first(count + 1U, 0U);
  std::vector<std::uint32_t> targets;
  targets.reserve(count);
  for (std::uint32_t id = 0U; id < count; ++id) {
    if (is_range_node(index.node(id))) {
      first[id + 1U] = static_cast<std::uint32_t>(targets.size());
      continue;
    }
    for (const OutEdge edge : dependencies(index.node(id))) {
      const std::uint32_t dep = index.find(edge.node);
      if (dep != DenseNodeIndex::kAbsent) {
        targets.push_back(dep);
      }
    }
    first[id + 1U] = static_cast<std::uint32_t>(targets.size());
  }

  constexpr std::uint32_t kUnvisited = UINT32_MAX;
  struct Visit {
    std::uint32_t index = kUnvisited;
    std::uint32_t lowlink = 0U;
    // One past the highest layer among the closed components this node's DFS subtree reads.
    std::uint32_t layer = 0U;
    bool on_stack = false;
  };
  std::vector<Visit> visits(count);

  // Tarjan's S, by dense id.
  std::vector<std::uint32_t> dfs_component_stack;
  dfs_component_stack.reserve(count);

  // A node's dense id and the position of its next unvisited edge in `targets`. A range node's frame takes
  // the innermost of `range_cursors` instead.
  struct Frame {
    std::uint32_t id;
    std::uint32_t next;
  };
  struct RangeCursor {
    DependencyList::iterator next;
    DependencyList::iterator end;
  };
  std::vector<Frame> frames;
  frames.reserve(count);
  std::vector<RangeCursor> range_cursors;

  ComponentList sccs;
  sccs.reserve(count, count);
  // The Kahn layer of each component: 0 when it reads no other, else one past the highest it reads.
  std::vector<std::uint32_t> layers;
  layers.reserve(count);
  std::vector<CellNodeId> component;
  std::uint32_t next_index = 0U;
  const auto discover = [&](std::uint32_t id) {
    visits[id] = Visit{next_index, next_index, 0U, true};
    ++next_index;
    dfs_component_stack.push_back(id);
    frames.push_back(Frame{id, first[id]});
    if (is_range_node(index.node(id))) {
      const DependencyList members = dependencies(index.node(id));
      range_cursors.push_back(RangeCursor{members.begin(), members.end()});
    }
  };
  // The next subset dependency of the innermost frame, or kAbsent when its edges are exhausted.
  const auto advance = [&](Frame& top) {
    if (!is_range_node(index.node(top.id))) {
      return top.next != first[top.id + 1U] ? targets[top.next++] : DenseNodeIndex::kAbsent;
    }
    RangeCursor& cursor = range_cursors.back();
    while (cursor.next != cursor.end) {
      const std::uint32_t dep = index.find((*cursor.next).node);
      ++cursor.next;
      if (dep != DenseNodeIndex::kAbsent) {
        return dep;
      }
    }
    return DenseNodeIndex::kAbsent;
  };

  for (std::uint32_t root = 0U; root < count; ++root) {
    if (visits[root].index != kUnvisited) {
      continue;
    }
    discover(root);

    while (!frames.empty()) {
      Frame& top = frames.back();
      Visit& top_visit = visits[top.id];
      const std::uint32_t neighbor = advance(top);
      if (neighbor != DenseNodeIndex::kAbsent) {
        const Visit& seen = visits[neighbor];
        if (seen.index != kUnvisited) {
          // A back edge into a node still on the component stack tightens the lowlink; an edge into a closed
          // SCC puts this one in a later layer.
          if (!seen.on_stack) {
            top_visit.layer = std::max(top_visit.layer, seen.layer + 1U);
          } else if (seen.index < top_visit.lowlink) {
            top_visit.lowlink = seen.index;
          }
        } else {
          // Tree edge: descend. `top` is not used past this push.
          discover(neighbor);
        }
        continue;
      }
      // Every edge is processed: close the SCC rooted here if this is its root, then pass the lowlink up.
      const std::uint32_t finished = top.id;
      const Visit finished_visit = top_visit;
      frames.pop_back();
      if (is_range_node(index.node(finished))) {
        range_cursors.pop_back();
      }

      if (finished_visit.lowlink == finished_visit.index) {
        component.clear();
        while (true) {
          const std::uint32_t popped = dfs_component_stack.back();
          dfs_component_stack.pop_back();
          visits[popped].on_stack = false;
          visits[popped].layer = finished_visit.layer;
          component.push_back(index.node(popped));
          if (popped == finished) {
            break;
          }
        }
        // Pop order follows the DFS, which starts from whatever order the hash containers enumerated the
        // graph in, and that differs between standard libraries. The Gauss-Seidel solver commits a cyclic
        // component's members in this order, and a tautological cycle (`A1=B1+1`, `B1=A1-1`) settles on a
        // different pair depending on which goes first, so members take address order, which is also
        // Excel's top-left-first calculation chain.
        sort_cell_ids(component);
        sccs.push_back(component);
        layers.push_back(finished_visit.layer);
        if (!frames.empty()) {
          Visit& reader = visits[frames.back().id];
          reader.layer = std::max(reader.layer, finished_visit.layer + 1U);
        }
      } else {
        // Still open, so in the component of the node that reached it.
        Visit& reader = visits[frames.back().id];
        reader.lowlink = std::min(reader.lowlink, finished_visit.lowlink);
        reader.layer = std::max(reader.layer, finished_visit.layer);
      }
    }
  }

#ifndef NDEBUG
  {
    ComponentList reference;
    std::vector<std::uint32_t> reference_layers;
    ReferenceComponents(*this, nodes, &reference, &reference_layers);
    assert(SameComponents(sccs, reference) && reference_layers == layers);
  }
#endif

  // Tarjan emits SCCs in reverse-topological order, but which of several valid orders depends on hash
  // enumeration and adjacency insertion history. The order decides which of two overlapping spill producers
  // with no edge between them commits first, so it is re-derived from the layers and the addresses alone.
  return canonical_component_order(sccs, layers);
}

ComponentList DepGraph::canonical_component_order(const ComponentList& sccs, const std::vector<std::uint32_t>& layers) {
  // Layers as the parallel scheduler builds them, each taken in address order: the serial walk then commits in the
  // order the pooled driver settles a layer in. Members are sorted, so a component's front is its lowest address; a
  // range node sorts after every cell. Fronts of different components are different nodes, so the order is total.
  const std::size_t count = sccs.size();
  std::vector<std::uint64_t> fronts(count);
  for (std::size_t i = 0; i < count; ++i) {
    fronts[i] = order_key(sccs[i].front());
  }
  std::vector<std::uint64_t> sorted_fronts(fronts);
  sort_ascending(sorted_fronts);
  std::vector<std::size_t> by_address(count);
  for (std::size_t i = 0; i < count; ++i) {
    by_address[static_cast<std::size_t>(std::lower_bound(sorted_fronts.begin(), sorted_fronts.end(), fronts[i]) -
                                        sorted_fronts.begin())] = i;
  }
  // A counting sort by layer keeps the address order within each.
  std::vector<std::size_t> next_at(count + 1U, 0U);
  for (const std::uint32_t layer : layers) {
    ++next_at[layer + 1U];
  }
  for (std::size_t i = 0; i < count; ++i) {
    next_at[i + 1U] += next_at[i];
  }
  std::vector<std::size_t> order(count);
  for (const std::size_t i : by_address) {
    order[next_at[layers[i]]++] = i;
  }
  ComponentList ordered;
  ordered.reserve(count, sccs.member_count());
  for (const std::size_t i : order) {
    ordered.push_back(sccs[i]);
  }
  return ordered;
}

}  // namespace formulon::eval
