//
// Implementation of `DepGraph`. See `dep_graph.h` for the public contract.

#include "eval/dep_graph.h"

#include <algorithm>
#include <cassert>
#include <cstddef>
#include <cstdint>
#include <initializer_list>
#include <unordered_map>
#include <unordered_set>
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

// Numbers a graph walk's nodes 0..size()-1 in insertion order, so per-node walk state lives in flat vectors.
// Open addressing over a table fixed at construction: one allocation, no per-node node or bucket.
class DenseNodeIndex {
 public:
  static constexpr std::uint32_t kAbsent = UINT32_MAX;

  explicit DenseNodeIndex(std::size_t max_nodes) {
    unsigned bits = 4U;
    while ((std::size_t{1} << bits) < max_nodes * 2U) {
      ++bits;
    }
    shift_ = 64U - bits;
    mask_ = (std::size_t{1} << bits) - 1U;
    slots_.assign(mask_ + 1U, Slot{CellNodeId{}, kAbsent});
    nodes_.reserve(max_nodes);
  }

  /// The id of `node`, numbering it next when new. At most `max_nodes` distinct nodes.
  std::uint32_t intern(CellNodeId node) {
    Slot& slot = slots_[probe(node)];
    if (slot.id == kAbsent) {
      assert(nodes_.size() < nodes_.capacity());
      slot = Slot{node, static_cast<std::uint32_t>(nodes_.size())};
      nodes_.push_back(node);
    }
    return slot.id;
  }

  /// The id of `node`, or `kAbsent`.
  std::uint32_t find(CellNodeId node) const { return slots_[probe(node)].id; }

  CellNodeId node(std::uint32_t id) const { return nodes_[id]; }
  std::size_t size() const noexcept { return nodes_.size(); }

 private:
  struct Slot {
    CellNodeId key;
    std::uint32_t id;
  };
  static constexpr unsigned kBlockBits = 4U;
  static constexpr std::size_t kBlockMask = (std::size_t{1} << kBlockBits) - 1U;

  std::size_t probe(CellNodeId node) const {
    // Sixteen vertically adjacent cells share a block, so a chain's next lookup stays in cache; blocks are
    // scattered by Fibonacci hashing, which keeps a wide row from clustering under the mask.
    const std::uint64_t block = static_cast<std::uint64_t>(node.row >> kBlockBits) |
                                (static_cast<std::uint64_t>(node.col) << 16U) |
                                (static_cast<std::uint64_t>(node.sheet_id) << 30U);
    std::size_t slot =
        (static_cast<std::size_t>((block * 0x9E3779B97F4A7C15ULL) >> shift_) & ~kBlockMask) | (node.row & kBlockMask);
    while (slots_[slot].id != kAbsent && slots_[slot].key != node) {
      slot = (slot + 1U) & mask_;
    }
    return slot;
  }

  std::vector<Slot> slots_;
  std::vector<CellNodeId> nodes_;
  unsigned shift_ = 0U;
  std::size_t mask_ = 0U;
};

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

void DepGraph::rekey_cells(const CellRelocation& relocation) {
  std::unordered_map<CellNodeId, CellNodeId, CellNodeIdHash> moved;
  const auto note = [&](CellNodeId node) {
    if (node.sheet_id != relocation.sheet_id) {
      return;
    }
    CellNodeId to = node;
    const bool kept = relocation.relocate(to);
    assert(kept && "a removed cell must be detached before the re-key");
    (void)kept;
    if (to != node) {
      moved.emplace(node, to);
    }
  };
  for (const auto& entry : forward_) {
    note(entry.first);
  }
  for (const auto& entry : reverse_) {
    note(entry.first);
  }
  if (moved.empty()) {
    return;
  }
  begin_revision_batch();

  std::vector<Edge> learned;
  for (const auto& entry : moved) {
    if (const auto own = dynamic_by_dependent_.find(entry.first); own != dynamic_by_dependent_.end()) {
      for (const CellNodeId dependency : own->second) {
        learned.emplace_back(entry.first, dependency);
      }
    }
    if (const auto readers = reverse_.find(entry.first); readers != reverse_.end()) {
      for (const CellNodeId reader : readers->second) {
        if (has_dependency_source(reader, entry.first, DependencySource::kDynamicReference)) {
          learned.emplace_back(reader, entry.first);
        }
      }
    }
  }
  for (const Edge& edge : learned) {
    (void)remove_dependency_source(edge.first, edge.second, DependencySource::kDynamicReference);
  }

  const auto map = [&](CellNodeId node) {
    const auto it = moved.find(node);
    return it == moved.end() ? node : it->second;
  };

  // Detach the provenance of every edge with a moved endpoint; it is re-inserted under the new keys below.
  std::vector<std::pair<Edge, std::uint8_t>> sources;
  const auto take = [&](const Edge& edge) {
    const auto it = edge_sources_.find(edge);
    assert(it != edge_sources_.end());
    assert((it->second & source_bit(DependencySource::kDynamicReference)) == 0U);
    if ((it->second & source_bit(DependencySource::kSpillFootprint)) != 0U) {
      spill_footprint_edges_.erase(edge);
    }
    sources.emplace_back(edge, it->second);
    edge_sources_.erase(it);
  };
  std::unordered_set<CellNodeId, CellNodeIdHash> forward_keys;
  std::unordered_set<CellNodeId, CellNodeIdHash> reverse_keys;
  for (const auto& entry : moved) {
    if (const auto deps = forward_.find(entry.first); deps != forward_.end()) {
      forward_keys.insert(entry.first);
      for (const CellNodeId dependency : deps->second) {
        take(Edge{entry.first, dependency});
        reverse_keys.insert(dependency);
      }
    }
    if (const auto readers = reverse_.find(entry.first); readers != reverse_.end()) {
      reverse_keys.insert(entry.first);
      for (const CellNodeId reader : readers->second) {
        forward_keys.insert(reader);
        // An edge between two moved nodes was taken from its reader's side.
        if (moved.count(reader) == 0U) {
          take(Edge{reader, entry.first});
        }
      }
    }
  }
  for (const auto& [edge, mask] : sources) {
    const Edge to{map(edge.first), map(edge.second)};
    const bool inserted = edge_sources_.emplace(to, mask).second;
    assert(inserted);
    (void)inserted;
    if ((mask & source_bit(DependencySource::kSpillFootprint)) != 0U) {
      spill_footprint_edges_.insert(to);
    }
  }

  // Rewrite neighbour lists in place, which keeps their order, then move the buckets themselves.
  for (const CellNodeId key : forward_keys) {
    for (CellNodeId& dependency : forward_.find(key)->second) {
      dependency = map(dependency);
    }
  }
  for (const CellNodeId key : reverse_keys) {
    for (CellNodeId& reader : reverse_.find(key)->second) {
      reader = map(reader);
    }
  }
  const auto move_buckets = [&](AdjacencyMap& adjacency) {
    std::vector<AdjacencyMap::node_type> detached;
    for (const auto& entry : moved) {
      AdjacencyMap::node_type bucket = adjacency.extract(entry.first);
      if (!bucket.empty()) {
        bucket.key() = entry.second;
        detached.push_back(std::move(bucket));
      }
    }
    for (AdjacencyMap::node_type& bucket : detached) {
      const bool inserted = adjacency.insert(std::move(bucket)).inserted;
      assert(inserted);
      (void)inserted;
    }
  };
  move_buckets(forward_);
  move_buckets(reverse_);
  note_revision_change();
  end_revision_batch();
}

std::vector<CellNodeId> DepGraph::cells_removed_by(const CellRelocation& relocation) const {
  std::unordered_set<CellNodeId, CellNodeIdHash> removed;
  const auto note = [&](CellNodeId node) {
    CellNodeId to = node;
    if (!relocation.relocate(to)) {
      removed.insert(node);
    }
  };
  for (const auto& entry : forward_) {
    note(entry.first);
  }
  for (const auto& entry : reverse_) {
    note(entry.first);
  }
  return std::vector<CellNodeId>(removed.begin(), removed.end());
}

void DepGraph::clear_all_dynamic_dependencies() {
  std::vector<CellNodeId> readers;
  readers.reserve(dynamic_by_dependent_.size());
  for (const auto& entry : dynamic_by_dependent_) {
    readers.push_back(entry.first);
  }
  begin_revision_batch();
  for (const CellNodeId reader : readers) {
    clear_dynamic_dependencies_of(reader);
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
  const std::vector<CellNodeId>& dependencies = graph.dependencies_of_ref(only);
  return std::find(dependencies.begin(), dependencies.end(), only) != dependencies.end();
}

bool closes_through_dynamic_edge(ComponentCells component, const DepGraph& graph) {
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
  DenseNodeIndex index(forward_.size() + reverse_.size());
  std::vector<std::uint8_t> colour;
  colour.reserve(forward_.size() + reverse_.size());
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
    const std::vector<CellNodeId>* adjacency;
    std::size_t next;
    std::uint32_t id;
  };
  std::vector<Frame> frames;
  bool cyclic = false;
  for (const auto& root : forward_) {
    std::uint32_t root_id = 0U;
    if (!reach(root.first, &root_id)) {
      continue;
    }
    frames.push_back(Frame{&root.second, 0U, root_id});
    while (!frames.empty()) {
      Frame& top = frames.back();
      if (top.next == top.adjacency->size()) {
        colour[top.id] = kDone;
        frames.pop_back();
        continue;
      }
      const CellNodeId next = (*top.adjacency)[top.next++];
      std::uint32_t next_id = 0U;
      if (!reach(next, &next_id)) {
        cyclic = cyclic || colour[next_id] == kOnPath;
        continue;
      }
      frames.push_back(Frame{&dependencies_of_ref(next), 0U, next_id});
    }
  }
  *visited += static_cast<std::uint64_t>(colour.size());
  return cyclic;
}

ComponentList DepGraph::tarjan_scc_subset(const std::vector<CellNodeId>& nodes) const {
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
    const std::vector<CellNodeId>* adjacency = nullptr;
  };
  std::vector<Visit> visits(index.size());

  // Tarjan's S, by dense id.
  std::vector<std::uint32_t> dfs_component_stack;
  dfs_component_stack.reserve(nodes.size());

  // Frame for the explicit stack: the node's dense id and the next position
  // in its dependency list.
  struct Frame {
    std::uint32_t id;
    std::size_t neighbor_idx;
  };
  std::vector<Frame> frames;
  frames.reserve(nodes.size());

  ComponentList sccs;
  sccs.reserve(nodes.size(), nodes.size());
  std::vector<ComponentEdge> component_edges;
  std::vector<CellNodeId> component;
  std::vector<std::uint32_t> closing;
  std::uint32_t next_index = 0U;
  const auto discover = [&](std::uint32_t id) {
    Visit& visit = visits[id];
    visit = Visit{next_index, next_index, 0U, true, &dependencies_of_ref(index.node(id))};
    ++next_index;
    dfs_component_stack.push_back(id);
    frames.push_back(Frame{id, 0U});
  };

  for (std::uint32_t root = 0U; root < index.size(); ++root) {
    if (visits[root].index != kUnvisited) {
      continue;
    }
    discover(root);

    while (!frames.empty()) {
      Frame& top = frames.back();
      Visit& top_visit = visits[top.id];
      if (top.neighbor_idx < top_visit.adjacency->size()) {
        const std::uint32_t neighbor = index.find((*top_visit.adjacency)[top.neighbor_idx++]);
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
            for (const CellNodeId dependency : *visits[member].adjacency) {
              const std::uint32_t dep = index.find(dependency);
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

  // Tarjan emits SCCs in reverse-topological order, but which of several
  // valid orders depends on hash enumeration and adjacency insertion history.
  // The order decides which of two overlapping spill producers with no edge
  // between them commits first, so it is re-derived from the edge set and
  // the addresses alone.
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
  const auto earlier = [&sccs](std::uint32_t lhs, std::uint32_t rhs) {
    return CellNodeIdOrder{}(sccs[lhs].front(), sccs[rhs].front());
  };
  std::vector<std::uint32_t> frontier;
  for (std::size_t i = 0; i < count; ++i) {
    if (in_degree[i] == 0U) {
      frontier.push_back(static_cast<std::uint32_t>(i));
    }
  }
  ComponentList ordered;
  ordered.reserve(count, sccs.member_count());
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
      ordered.push_back(sccs[current]);
    }
    frontier.swap(next_frontier);
  }
  return ordered;
}

}  // namespace formulon::eval
