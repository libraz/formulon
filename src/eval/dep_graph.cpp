//
// Implementation of `DepGraph`. See `dep_graph.h` for the public contract.

#include "eval/dep_graph.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <initializer_list>
#include <unordered_map>
#include <utility>
#include <vector>

#include "utils/index_sort.h"

namespace formulon::eval {
namespace {

// Erases the first occurrence of `target` from `vec`; no-op when absent.
void erase_first(std::vector<CellNodeId>& vec, CellNodeId target) {
  auto pos = std::find(vec.begin(), vec.end(), target);
  if (pos != vec.end()) {
    vec.erase(pos);
  }
}

// Erases the first `value` from `map[key]` and drops the bucket once it is empty; no-op when absent.
template <typename Map, typename Key, typename Value>
void erase_adjacent(Map& map, const Key& key, const Value& value) {
  const auto bucket = map.find(key);
  if (bucket != map.end()) {
    erase_first(bucket->second, value);
    if (bucket->second.empty()) {
      map.erase(bucket);
    }
  }
}

constexpr std::uint8_t source_bit(DepGraph::DependencySource source) noexcept {
  return static_cast<std::uint8_t>(source);
}

constexpr DepGraph::DependencySource kAllSources[] = {DepGraph::DependencySource::kAuthored,
                                                      DepGraph::DependencySource::kSpillFootprint,
                                                      DepGraph::DependencySource::kDynamicReference};

constexpr std::uint8_t all_source_bits() noexcept {
  std::uint8_t mask = 0;
  for (const DepGraph::DependencySource source : kAllSources) {
    mask = static_cast<std::uint8_t>(mask | source_bit(source));
  }
  return mask;
}

constexpr std::uint8_t kAllSourceBits = all_source_bits();

}  // namespace

void DepGraph::note_revision_change() noexcept {
  if (revision_batch_depth_ != 0U) {
    revision_batch_changed_ = true;
  } else {
    ++revision_;
  }
}

void DepGraph::clear() noexcept {
  const bool had_edges = !edge_sources_.empty();
  forward_.clear();
  reverse_.clear();
  edge_sources_.clear();
  self_edge_count_ = 0U;
  spill_footprint_edges_.clear();
  dynamic_by_dependent_.clear();
  dynamic_edge_count_ = 0U;
  authored_edge_count_ = 0U;
  node_count_ = 0U;
  if (had_edges) {
    note_revision_change();
  }
}

void DepGraph::end_revision_batch() noexcept {
  if (revision_batch_depth_ == 0U) {
    return;
  }
  --revision_batch_depth_;
  if (revision_batch_depth_ == 0U && revision_batch_changed_) {
    ++revision_;
    revision_batch_changed_ = false;
  }
}

void DepGraph::add_dependency(CellNodeId dependent, CellNodeId dependency) {
  add_dependency_source(dependent, dependency, DependencySource::kAuthored);
}

bool DepGraph::is_known(CellNodeId node) const {
  return forward_.count(node) != 0U || reverse_.count(node) != 0U;
}

void DepGraph::note_source_added(const Edge& edge, DependencySource source) {
  if (source == DependencySource::kSpillFootprint) {
    spill_footprint_edges_.insert(edge);
  } else if (source == DependencySource::kAuthored) {
    ++authored_edge_count_;
  } else if (source == DependencySource::kDynamicReference) {
    dynamic_by_dependent_[edge.first].push_back(edge.second);
    ++dynamic_edge_count_;
  }
}

void DepGraph::note_source_removed(const Edge& edge, DependencySource source) {
  if (source == DependencySource::kSpillFootprint) {
    spill_footprint_edges_.erase(edge);
  } else if (source == DependencySource::kAuthored) {
    --authored_edge_count_;
  } else if (source == DependencySource::kDynamicReference) {
    // The bucket is already detached when a whole dependent is cleared.
    erase_adjacent(dynamic_by_dependent_, edge.first, edge.second);
    --dynamic_edge_count_;
  }
}

void DepGraph::add_dependency_source(CellNodeId dependent, CellNodeId dependency, DependencySource source) {
  const Edge edge{dependent, dependency};
  const std::uint8_t bit = source_bit(source);
  auto existing = edge_sources_.find(edge);
  if (existing != edge_sources_.end()) {
    if ((existing->second & bit) == 0U) {
      note_source_added(edge, source);
    }
    existing->second = static_cast<std::uint8_t>(existing->second | bit);
    return;
  }

  const bool dependent_was_known = is_known(dependent);
  const bool dependency_was_known = is_known(dependency);
  edge_sources_.emplace(edge, bit);
  if (dependent == dependency) {
    ++self_edge_count_;
  }
  note_source_added(edge, source);
  forward_[dependent].push_back(dependency);
  reverse_[dependency].push_back(dependent);
  if (!dependent_was_known && !is_range_node(dependent)) {
    ++node_count_;
  }
  if (!dependency_was_known && dependent != dependency && !is_range_node(dependency)) {
    ++node_count_;
  }
  note_revision_change();
}

bool DepGraph::remove_dependency_source(CellNodeId dependent, CellNodeId dependency, DependencySource source) {
  const Edge edge{dependent, dependency};
  const std::uint8_t bit = source_bit(source);
  auto existing = edge_sources_.find(edge);
  if (existing == edge_sources_.end() || (existing->second & bit) == 0U) {
    return false;
  }
  note_source_removed(edge, source);
  existing->second = static_cast<std::uint8_t>(existing->second & static_cast<std::uint8_t>(~bit));
  if (existing->second != 0U) {
    return false;
  }
  edge_sources_.erase(existing);
  if (dependent == dependency) {
    --self_edge_count_;
  }

  const bool dependent_was_known = is_known(dependent);
  const bool dependency_was_known = is_known(dependency);
  erase_adjacent(forward_, dependent, dependency);
  erase_adjacent(reverse_, dependency, dependent);

  const bool dependent_is_known = is_known(dependent);
  const bool dependency_is_known = is_known(dependency);
  if (dependent_was_known && !dependent_is_known && !is_range_node(dependent)) {
    --node_count_;
  }
  if (dependency != dependent && dependency_was_known && !dependency_is_known && !is_range_node(dependency)) {
    --node_count_;
  }
  note_revision_change();
  return true;
}

DepGraph::DependencyDelta DepGraph::replace_dependencies(DependencySource source, const std::vector<Edge>& desired) {
  DependencyDelta delta;
  const std::uint8_t bit = source_bit(source);
  const std::size_t current_count = source_edge_count(source);
  if (current_count == 0U && desired.empty()) {
    return delta;
  }
  begin_revision_batch();
  std::unordered_set<Edge, EdgeHash> wanted;
  wanted.reserve(desired.size());
  for (const Edge& edge : desired) {
    wanted.insert(edge);
  }

  std::vector<Edge> stale;
  if (source == DependencySource::kSpillFootprint) {
    stale.reserve(spill_footprint_edges_.size());
    for (const Edge& edge : spill_footprint_edges_) {
      if (wanted.count(edge) == 0U) {
        stale.push_back(edge);
      }
    }
  } else {
    stale.reserve(edge_sources_.size());
    for (const auto& [edge, mask] : edge_sources_) {
      if ((mask & bit) != 0U && wanted.count(edge) == 0U) {
        stale.push_back(edge);
      }
    }
  }
  for (const Edge& edge : stale) {
    // Report the removed source even when another source retains the adjacency.
    (void)remove_dependency_source(edge.first, edge.second, source);
    delta.removed.push_back(edge);
  }

  // `desired` order, first occurrence only, so adjacency order never follows the hash.
  for (const Edge& edge : desired) {
    if (wanted.erase(edge) == 0U) {
      continue;
    }
    if (!has_dependency_source(edge.first, edge.second, source)) {
      delta.added.push_back(edge);
      add_dependency_source(edge.first, edge.second, source);
    }
  }
  end_revision_batch();
  return delta;
}

bool DepGraph::has_dependency_source(CellNodeId dependent, CellNodeId dependency,
                                     DependencySource source) const noexcept {
  const auto pos = edge_sources_.find(Edge{dependent, dependency});
  return pos != edge_sources_.end() && (pos->second & source_bit(source)) != 0U;
}

std::size_t DepGraph::source_edge_count(DependencySource source) const noexcept {
  if (source == DependencySource::kSpillFootprint) {
    return spill_footprint_edges_.size();
  }
  if (source == DependencySource::kDynamicReference) {
    return dynamic_edge_count_;
  }
  return source == DependencySource::kAuthored ? authored_edge_count_ : 0U;
}

void DepGraph::replace_dynamic_dependencies(CellNodeId dependent, const std::vector<CellNodeId>& desired) {
  const auto current_it = dynamic_by_dependent_.find(dependent);
  std::vector<CellNodeId> current;
  if (current_it != dynamic_by_dependent_.end()) {
    current = current_it->second;
  }
  std::unordered_set<CellNodeId, CellNodeIdHash> wanted(desired.begin(), desired.end());
  begin_revision_batch();
  for (const CellNodeId dependency : current) {
    if (wanted.count(dependency) == 0U) {
      (void)remove_dependency_source(dependent, dependency, DependencySource::kDynamicReference);
    }
  }
  for (const CellNodeId dependency : desired) {
    if (!has_dependency_source(dependent, dependency, DependencySource::kDynamicReference)) {
      add_dependency_source(dependent, dependency, DependencySource::kDynamicReference);
    }
  }
  end_revision_batch();
  // Order is not part of the edge set: dynamic-only edges move to the tail in `desired` order without a revision bump.
  const auto forward = forward_.find(dependent);
  if (forward == forward_.end()) {
    return;
  }
  std::vector<CellNodeId>& order = forward->second;
  const auto tail = std::stable_partition(order.begin(), order.end(), [this, dependent](CellNodeId dependency) {
    return !is_dynamic_only_edge(dependent, dependency);
  });
  auto next = tail;
  for (const CellNodeId dependency : desired) {
    if (is_dynamic_only_edge(dependent, dependency) && wanted.erase(dependency) != 0U) {
      *next++ = dependency;
    }
  }
}

std::vector<CellNodeId> DepGraph::dependencies_of_source(CellNodeId dependent, DependencySource source) const {
  std::vector<CellNodeId> dependencies;
  for (const CellNodeId dependency : dependencies_of_ref(dependent)) {
    if (has_dependency_source(dependent, dependency, source)) {
      dependencies.push_back(dependency);
    }
  }
  return dependencies;
}

void DepGraph::clear_dynamic_dependencies_of(CellNodeId dependent) {
  const auto pos = dynamic_by_dependent_.find(dependent);
  if (pos == dynamic_by_dependent_.end()) {
    return;
  }
  const bool dependent_was_known = is_known(dependent);
  std::vector<CellNodeId> dependencies = std::move(pos->second);
  dynamic_by_dependent_.erase(pos);
  clear_outgoing_sources(dependent, dependencies, source_bit(DependencySource::kDynamicReference), dependent_was_known);
}

bool DepGraph::is_dynamic_only_edge(CellNodeId dependent, CellNodeId dependency) const noexcept {
  const auto pos = edge_sources_.find(Edge{dependent, dependency});
  return pos != edge_sources_.end() && pos->second == source_bit(DependencySource::kDynamicReference);
}

void DepGraph::remove_all_sources(CellNodeId dependent, CellNodeId dependency, std::uint8_t mask) {
  for (const DependencySource source : kAllSources) {
    if ((mask & source_bit(source)) != 0U) {
      remove_dependency_source(dependent, dependency, source);
    }
  }
}

void DepGraph::remove_edge_sources(CellNodeId dependent, CellNodeId dependency) {
  const auto pos = edge_sources_.find(Edge{dependent, dependency});
  if (pos != edge_sources_.end()) {
    remove_all_sources(dependent, dependency, pos->second);
  }
}

void DepGraph::clear_outgoing_sources(CellNodeId dependent, const std::vector<CellNodeId>& dependencies,
                                      std::uint8_t source_mask, bool dependent_was_known) {
  bool edge_set_changed = false;
  for (CellNodeId dependency : dependencies) {
    const auto edge = edge_sources_.find(Edge{dependent, dependency});
    if (edge == edge_sources_.end()) {
      continue;
    }
    const std::uint8_t removed_mask = static_cast<std::uint8_t>(edge->second & source_mask);
    if (removed_mask == 0U) {
      continue;
    }
    for (const DependencySource source : kAllSources) {
      if ((removed_mask & source_bit(source)) != 0U) {
        note_source_removed(Edge{dependent, dependency}, source);
      }
    }

    edge->second = static_cast<std::uint8_t>(edge->second & static_cast<std::uint8_t>(~removed_mask));
    if (edge->second != 0U) {
      continue;
    }
    edge_set_changed = true;
    edge_sources_.erase(edge);
    if (dependent == dependency) {
      --self_edge_count_;
    }

    // Targets are distinct, so each reverse bucket is edited once; the source list is compacted below.
    erase_adjacent(reverse_, dependency, dependent);

    if (dependency != dependent && !is_range_node(dependency) && !is_known(dependency)) {
      --node_count_;
    }
  }

  const auto forward = forward_.find(dependent);
  if (forward != forward_.end()) {
    std::vector<CellNodeId>& adjacency = forward->second;
    const auto retained_end = std::remove_if(adjacency.begin(), adjacency.end(), [&](CellNodeId dependency) {
      return edge_sources_.find(Edge{dependent, dependency}) == edge_sources_.end();
    });
    adjacency.erase(retained_end, adjacency.end());
    if (adjacency.empty()) {
      forward_.erase(forward);
    }
  }

  if (dependent_was_known && !is_range_node(dependent) && !is_known(dependent)) {
    --node_count_;
  }
  if (edge_set_changed) {
    note_revision_change();
  }
}

void DepGraph::clear_dependencies_of(CellNodeId dependent) {
  auto fwd = forward_.find(dependent);
  if (fwd == forward_.end()) {
    return;
  }
  const bool dependent_was_known = is_known(dependent);
  std::vector<CellNodeId> dependencies = std::move(fwd->second);
  forward_.erase(fwd);
  dynamic_by_dependent_.erase(dependent);
  clear_outgoing_sources(dependent, dependencies, kAllSourceBits, dependent_was_known);
}

void DepGraph::remove_node(CellNodeId node) {
  // Detach both buckets whole so no per-edge removal shifts a high-degree list.
  begin_revision_batch();
  clear_dependencies_of(node);
  auto rev = reverse_.find(node);
  if (rev == reverse_.end()) {
    end_revision_batch();
    return;
  }
  const bool node_was_known = is_known(node);
  std::vector<CellNodeId> dependents = std::move(rev->second);
  reverse_.erase(rev);
  for (CellNodeId dependent : dependents) {
    remove_edge_sources(dependent, node);
  }
  if (node_was_known && !is_range_node(node)) {
    --node_count_;
  }
  end_revision_batch();
}

std::vector<CellNodeId> DepGraph::dependents_of(CellNodeId node) const {
  return dependents_of_ref(node);
}

std::vector<CellNodeId> DepGraph::dependencies_of(CellNodeId node) const {
  return dependencies_of_ref(node);
}

namespace {

template <typename Map>
const std::vector<CellNodeId>& adjacency_or_empty(const Map& adjacency, CellNodeId node) noexcept {
  static const std::vector<CellNodeId> kEmpty;
  const auto pos = adjacency.find(node);
  return pos == adjacency.end() ? kEmpty : pos->second;
}

}  // namespace

const std::vector<CellNodeId>& DepGraph::dependencies_of_ref(CellNodeId node) const noexcept {
  return adjacency_or_empty(forward_, node);
}

const std::vector<CellNodeId>& DepGraph::dependents_of_ref(CellNodeId node) const noexcept {
  return adjacency_or_empty(reverse_, node);
}

void sort_cell_ids(std::vector<CellNodeId>& cells) {
  sort_by_index(cells, CellNodeIdOrder{});
}

void sort_unique_cell_ids(std::vector<CellNodeId>& cells) {
  sort_cell_ids(cells);
  cells.erase(std::unique(cells.begin(), cells.end()), cells.end());
}

bool is_cyclic_component(const std::vector<CellNodeId>& component, const DepGraph& graph) noexcept {
  if (component.size() != 1U) {
    return component.size() > 1U;
  }
  if (!graph.has_self_edges()) {
    return false;
  }
  const CellNodeId only = component.front();
  const std::vector<CellNodeId>& dependencies = graph.dependencies_of_ref(only);
  return std::find(dependencies.begin(), dependencies.end(), only) != dependencies.end();
}

bool closes_through_dynamic_edge(const std::vector<CellNodeId>& component, const DepGraph& graph) {
  // Dynamic-only edges are rare, so membership is only searched for them.
  for (const CellNodeId member : component) {
    for (const CellNodeId dependency : graph.dependencies_of_ref(member)) {
      if (graph.is_dynamic_only_edge(member, dependency) &&
          std::find(component.begin(), component.end(), dependency) != component.end()) {
        return true;
      }
    }
  }
  return false;
}

std::size_t cell_count_of_component(const std::vector<CellNodeId>& component) {
  return static_cast<std::size_t>(
      std::count_if(component.begin(), component.end(), [](CellNodeId node) { return !is_range_node(node); }));
}

std::vector<CellNodeId> cells_of_component(const std::vector<CellNodeId>& component) {
  std::vector<CellNodeId> cells;
  cells.reserve(component.size());
  for (const CellNodeId node : component) {
    if (!is_range_node(node)) {
      cells.push_back(node);
    }
  }
  return cells;
}

bool DepGraph::rect_cell_depends_on(CellNodeId node, std::uint32_t row_first, std::uint32_t col_first,
                                    std::uint32_t row_last, std::uint32_t col_last) const {
  std::unordered_set<CellNodeId, CellNodeIdHash> seen;
  std::vector<CellNodeId> queue{node};
  seen.insert(node);
  for (std::size_t head = 0; head < queue.size(); ++head) {
    for (const CellNodeId dependent : dependents_of_ref(queue[head])) {
      if (!seen.insert(dependent).second) {
        continue;
      }
      if (dependent.sheet_id == node.sheet_id && dependent.row >= row_first && dependent.row <= row_last &&
          dependent.col >= col_first && dependent.col <= col_last) {
        return true;
      }
      queue.push_back(dependent);
    }
  }
  return false;
}

void DepGraph::collect_nodes(std::unordered_set<CellNodeId, CellNodeIdHash>* out) const {
  for (const auto& edge : forward_) {
    out->insert(edge.first);
  }
  for (const auto& edge : reverse_) {
    out->insert(edge.first);
  }
}

bool DepGraph::has_cycle(std::uint64_t* visited) const {
  // Iterative three-colour DFS over the dependency edges; an edge into a node
  // still on the path closes a cycle. Every node with an edge is reached from
  // a `forward_` key, since empty adjacency buckets are erased.
  enum : std::uint8_t { kOnPath = 1U, kDone = 2U };
  std::unordered_map<CellNodeId, std::uint8_t, CellNodeIdHash> colour;
  colour.reserve(forward_.size() + reverse_.size());
  struct Frame {
    const std::vector<CellNodeId>* adjacency;
    std::size_t next;
    std::uint8_t* colour;
  };
  std::vector<Frame> frames;
  bool cyclic = false;
  for (const auto& root : forward_) {
    const auto inserted = colour.emplace(root.first, kOnPath);
    if (!inserted.second) {
      continue;
    }
    frames.push_back(Frame{&root.second, 0U, &inserted.first->second});
    while (!frames.empty()) {
      Frame& top = frames.back();
      if (top.next == top.adjacency->size()) {
        *top.colour = kDone;
        frames.pop_back();
        continue;
      }
      const CellNodeId next = (*top.adjacency)[top.next++];
      const auto seen = colour.emplace(next, kOnPath);
      if (!seen.second) {
        cyclic = cyclic || seen.first->second == kOnPath;
        continue;
      }
      frames.push_back(Frame{&dependencies_of_ref(next), 0U, &seen.first->second});
    }
  }
  *visited += static_cast<std::uint64_t>(colour.size());
  return cyclic;
}

std::vector<std::vector<CellNodeId>> DepGraph::tarjan_scc_subset(
    const std::unordered_set<CellNodeId, CellNodeIdHash>& nodes) const {
  // Iterative Tarjan to avoid blowing the WASM stack on deep dependency
  // chains. Algorithm summary:
  //
  //   index    — DFS discovery index of the node.
  //   lowlink  — smallest index reachable from the node through tree or back
  //              edges that are still on the explicit `dfs_component_stack`.
  //   on_stack — whether the node is currently on `dfs_component_stack`.
  //
  // When a node finishes (we have visited every neighbor) and
  // `lowlink == index`, pop everything down to that node from
  // `dfs_component_stack` to form an SCC.
  //
  // The classic recursive version uses C++ recursion for the DFS. Here we
  // use a `Frame` stack that records the "neighbor iterator position" so
  // we can resume after a recursive descent without using the C++ stack.

  TarjanVisits visits;
  visits.reserve(nodes.size());

  // Tarjan's S, with each member's visit record so a pop needs no lookup.
  std::vector<std::pair<CellNodeId, TarjanVisit*>> dfs_component_stack;
  dfs_component_stack.reserve(nodes.size());

  // Frame for the explicit stack: the node's visit record, its dependency
  // list and the next position in it.
  struct Frame {
    TarjanVisit* visit;
    const std::vector<CellNodeId>* adjacency;
    std::size_t neighbor_idx;
  };
  std::vector<Frame> frames;
  frames.reserve(nodes.size());

  std::vector<std::vector<CellNodeId>> sccs;
  std::vector<ComponentEdge> component_edges;
  std::vector<const TarjanVisit*> closing;
  std::int64_t next_index = 0;
  // Element addresses of an unordered_map survive rehashing.
  const auto discover = [&](CellNodeId node) {
    const std::vector<CellNodeId>* adjacency = &dependencies_of_ref(node);
    TarjanVisit* visit = &visits.emplace(node, TarjanVisit{next_index, next_index, 0U, true, adjacency}).first->second;
    ++next_index;
    dfs_component_stack.emplace_back(node, visit);
    frames.push_back(Frame{visit, adjacency, 0U});
  };

  for (CellNodeId root : nodes) {
    if (visits.count(root) != 0U) {
      continue;
    }
    discover(root);

    while (!frames.empty()) {
      Frame& top = frames.back();
      if (top.neighbor_idx < top.adjacency->size()) {
        const CellNodeId neighbor = (*top.adjacency)[top.neighbor_idx++];
        const auto seen = visits.find(neighbor);
        if (seen != visits.end()) {
          // Back edge into an ancestor still on the component stack tightens
          // the lowlink; an edge into a closed SCC is ignored.
          if (seen->second.on_stack && seen->second.index < top.visit->lowlink) {
            top.visit->lowlink = seen->second.index;
          }
        } else if (nodes.count(neighbor) != 0U) {
          // Tree edge: descend. `top` is not used past this push.
          discover(neighbor);
        }
      } else {
        // All neighbors processed: maybe close the SCC rooted at this
        // node, then pop the frame and propagate the lowlink to the
        // parent.
        TarjanVisit* finished = top.visit;
        frames.pop_back();

        if (finished->lowlink == finished->index) {
          // Root of an SCC — pop everything down to `finished`.
          const std::size_t component_index = sccs.size();
          std::vector<CellNodeId> component;
          closing.clear();
          while (true) {
            const std::pair<CellNodeId, TarjanVisit*> popped = dfs_component_stack.back();
            dfs_component_stack.pop_back();
            popped.second->on_stack = false;
            popped.second->component = component_index;
            component.push_back(popped.first);
            closing.push_back(popped.second);
            if (popped.second == finished) {
              break;
            }
          }
          // Every subset dependency of a closing member is already visited and, unless in this component, closed.
          for (const TarjanVisit* member : closing) {
            for (const CellNodeId dependency : *member->adjacency) {
              const auto it = visits.find(dependency);
              if (it != visits.end() && it->second.component != component_index) {
                component_edges.emplace_back(static_cast<std::uint32_t>(it->second.component),
                                             static_cast<std::uint32_t>(component_index));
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
          sccs.push_back(std::move(component));
        }

        if (!frames.empty() && finished->lowlink < frames.back().visit->lowlink) {
          frames.back().visit->lowlink = finished->lowlink;
        }
      }
    }
  }

  // Tarjan emits SCCs in reverse-topological order, but which of several
  // valid orders depends on hash enumeration and adjacency insertion history.
  // The order decides which of two overlapping spill producers with no edge
  // between them commits first, so it is re-derived from the edge set and
  // the addresses alone.
  return canonical_component_order(std::move(sccs), component_edges);
}

std::vector<std::vector<CellNodeId>> DepGraph::canonical_component_order(std::vector<std::vector<CellNodeId>> sccs,
                                                                         const std::vector<ComponentEdge>& edges) {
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
  const auto earlier = [&sccs](std::uint32_t lhs, std::uint32_t rhs) {
    return CellNodeIdOrder{}(sccs[lhs].front(), sccs[rhs].front());
  };
  std::vector<std::uint32_t> frontier;
  for (std::size_t i = 0; i < count; ++i) {
    if (in_degree[i] == 0U) {
      frontier.push_back(static_cast<std::uint32_t>(i));
    }
  }
  std::vector<std::vector<CellNodeId>> ordered;
  ordered.reserve(count);
  std::vector<std::uint32_t> next_frontier;
  while (!frontier.empty()) {
    sort_index_order(frontier, make_index_less(earlier));
    next_frontier.clear();
    for (const std::uint32_t current : frontier) {
      for (std::size_t k = first[current]; k < first[current + 1U]; ++k) {
        const std::uint32_t successor = successors[k];
        if (--in_degree[successor] == 0U) {
          next_frontier.push_back(successor);
        }
      }
      ordered.push_back(std::move(sccs[current]));
    }
    frontier.swap(next_frontier);
  }
  return ordered;
}

}  // namespace formulon::eval
