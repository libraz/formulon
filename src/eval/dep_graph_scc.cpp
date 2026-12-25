//
// The graph algorithms of `DepGraph`: cycle detection, strongly connected
// components over a node subset (iterative Tarjan), their canonical
// evaluation order, and the sorted cell-id helpers those orders use.

#include <algorithm>
#include <cassert>
#include <cstddef>
#include <cstdint>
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

std::size_t cell_count_of_component(ComponentCells component) {
  return static_cast<std::size_t>(
      std::count_if(component.begin(), component.end(), [](CellNodeId node) { return !is_range_node(node); }));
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

bool DepGraph::has_cycle(std::uint64_t* visited) const {
  // Iterative three-colour DFS over the dependency edges; an edge into a node
  // still on the path closes a cycle. Every node that reads something has a
  // record, so rooting a walk at each record visits every node on a cycle.
  enum : std::uint8_t { kOnPath = 1U, kDone = 2U };
  // A formula member read only through a covering rectangle has no record but is reached through its range node.
  std::size_t reachable = nodes_.size();
  for (const FormulaMembers& sheet : formula_members_) {
    reachable += sheet.cells.size();
  }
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
// components in the same order with the same condensation edges, before canonical ordering.
void ReferenceComponents(const DepGraph& graph, const std::vector<CellNodeId>& nodes, ComponentList* out,
                         std::vector<std::pair<std::uint32_t, std::uint32_t>>* out_edges) {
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
  std::vector<std::pair<std::uint32_t, std::uint32_t>> component_edges;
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
          for (const std::uint32_t member : closing) {
            for (const OutEdge edge : visits[member].adjacency) {
              const std::uint32_t dep = index.find(edge.node);
              if (dep != DenseNodeIndex::kAbsent && visits[dep].component != component_index) {
                component_edges.emplace_back(visits[dep].component, component_index);
              }
            }
          }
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
  *out_edges = std::move(component_edges);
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
    std::uint32_t component = 0U;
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
  std::vector<ComponentEdge> component_edges;
  std::vector<CellNodeId> component;
  std::vector<std::uint32_t> closing;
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
          // A back edge into a node still on the component stack tightens the lowlink; one into a closed SCC
          // is ignored.
          if (seen.on_stack && seen.index < top_visit.lowlink) {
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
        const auto add_edge = [&](std::uint32_t dep) {
          if (visits[dep].component != component_index) {
            component_edges.emplace_back(visits[dep].component, component_index);
          }
        };
        for (const std::uint32_t member : closing) {
          if (is_range_node(index.node(member))) {
            for (const OutEdge edge : dependencies(index.node(member))) {
              const std::uint32_t dep = index.find(edge.node);
              if (dep != DenseNodeIndex::kAbsent) {
                add_edge(dep);
              }
            }
            continue;
          }
          for (std::uint32_t k = first[member]; k < first[member + 1U]; ++k) {
            add_edge(targets[k]);
          }
        }
        // Pop order follows the DFS, which starts from whatever order the hash containers enumerated the
        // graph in, and that differs between standard libraries. The Gauss-Seidel solver commits a cyclic
        // component's members in this order, and a tautological cycle (`A1=B1+1`, `B1=A1-1`) settles on a
        // different pair depending on which goes first, so members take address order, which is also
        // Excel's top-left-first calculation chain.
        sort_cell_ids(component);
        sccs.push_back(component);
      }

      if (!frames.empty() && finished_visit.lowlink < visits[frames.back().id].lowlink) {
        visits[frames.back().id].lowlink = finished_visit.lowlink;
      }
    }
  }

#ifndef NDEBUG
  {
    ComponentList reference;
    std::vector<ComponentEdge> reference_edges;
    ReferenceComponents(*this, nodes, &reference, &reference_edges);
    assert(SameComponents(sccs, reference) && reference_edges == component_edges);
  }
#endif

  // Tarjan emits SCCs in reverse-topological order, but which of several valid orders depends on hash
  // enumeration and adjacency insertion history. The order decides which of two overlapping spill producers
  // with no edge between them commits first, so it is re-derived from the edge set and the addresses alone.
  return canonical_component_order(sccs, component_edges);
}

ComponentList DepGraph::canonical_component_order(const ComponentList& sccs, const std::vector<ComponentEdge>& edges) {
  const std::size_t count = sccs.size();
  // Successor lists in one array: component c's readers are successors[first[c] .. first[c + 1]).
  std::vector<std::size_t> first(count + 1U, 0U);
  std::vector<std::size_t> in_degree(count, 0U);
  for (const ComponentEdge& edge : edges) {
    ++first[edge.first + 1U];
    ++in_degree[edge.second];
  }
  for (std::size_t i = 0; i < count; ++i) {
    first[i + 1U] += first[i];
  }
  std::vector<std::uint32_t> successors(edges.size());
  {
    std::vector<std::size_t> fill(first.begin(), first.end() - 1);
    for (const ComponentEdge& edge : edges) {
      successors[fill[edge.first]++] = edge.second;
    }
  }

  // Kahn layers, as the parallel scheduler builds them, each taken in
  // address order: the serial walk then commits in the order the pooled
  // driver settles a layer in. Members are sorted, so a component's front is
  // its lowest address; a range node sorts after every cell.
  // Fronts of different components are different nodes, so the order is total.
  // Each front's rank among all fronts, from one integer sort of their order keys; a layer then sorts ranks.
  std::vector<std::uint64_t> front_keys(count);
  for (std::size_t i = 0; i < count; ++i) {
    front_keys[i] = order_key(sccs[i].front());
  }
  std::vector<std::uint64_t> sorted_fronts(front_keys);
  sort_ascending(sorted_fronts);
  std::vector<std::uint32_t> rank(count);
  std::vector<std::uint32_t> component_at(count);
  for (std::size_t i = 0; i < count; ++i) {
    const auto at = static_cast<std::uint32_t>(
        std::lower_bound(sorted_fronts.begin(), sorted_fronts.end(), front_keys[i]) - sorted_fronts.begin());
    rank[i] = at;
    component_at[at] = static_cast<std::uint32_t>(i);
  }
  std::vector<std::uint64_t> frontier;
  for (std::size_t i = 0; i < count; ++i) {
    if (in_degree[i] == 0U) {
      frontier.push_back(rank[i]);
    }
  }
  ComponentList ordered;
  ordered.reserve(count, sccs.member_count());
  std::vector<std::uint64_t> next_frontier;
  while (!frontier.empty()) {
    sort_ascending(frontier);
    next_frontier.clear();
    for (const std::uint64_t at : frontier) {
      const std::uint32_t current = component_at[static_cast<std::size_t>(at)];
      for (std::size_t k = first[current]; k < first[current + 1U]; ++k) {
        const std::uint32_t successor = successors[k];
        if (--in_degree[successor] == 0U) {
          next_frontier.push_back(rank[successor]);
        }
      }
      ordered.push_back(sccs[current]);
    }
    frontier.swap(next_frontier);
  }
  return ordered;
}

}  // namespace formulon::eval
