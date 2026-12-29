//
// Implementation of `DepGraph`. See `dep_graph.h` for the public contract.

#include "eval/dep_graph.h"

#include <algorithm>
#include <cassert>
#include <cstddef>
#include <cstdint>
#include <initializer_list>
#include <iterator>
#include <map>
#include <optional>
#include <set>
#include <unordered_set>
#include <utility>
#include <vector>

#include "eval/dep_extractor.h"
#include "eval/range_dep_index.h"

namespace formulon::eval {
namespace {

using OutEdge = DepGraph::OutEdge;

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

// Up to this many existing out-edges, a bulk authored add finds repeats by scanning them.
constexpr std::size_t kScannedOutEdges = 16U;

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

// Formula membership key, the same packing as the sheet's formula-cell index.
constexpr std::uint64_t member_key(std::uint32_t row, std::uint32_t col) noexcept {
  return (static_cast<std::uint64_t>(col) << 32U) | row;
}

}  // namespace

void DepGraph::ReaderList::erase(CellNodeId reader) {
  if (empty()) {
    return;
  }
  if (*begin() == reader) {
    ++head_;
    // The removed entries go once they are half the storage, so each is moved past at most once on average.
    if (head_ * 2U >= cells_.size()) {
      cells_.erase(cells_.begin(), cells_.begin() + static_cast<std::ptrdiff_t>(head_));
      head_ = 0;
    }
    return;
  }
  // Each reader is listed once, so the last entry can be tried ahead of the others.
  if (cells_.back() == reader) {
    cells_.pop_back();
    return;
  }
  const auto pos = std::find(cells_.begin() + static_cast<std::ptrdiff_t>(head_), cells_.end(), reader);
  if (pos != cells_.end()) {
    cells_.erase(pos);
  }
}

void DepGraph::note_revision_change() noexcept {
  if (revision_batch_depth_ != 0U) {
    revision_batch_changed_ = true;
  } else {
    ++revision_;
  }
}

void DepGraph::clear() noexcept {
  const bool had_edges = !nodes_.empty() || !formula_members_.empty();
  nodes_.clear();
  self_edge_count_ = 0U;
  spill_footprint_edges_.clear();
  dynamic_by_dependent_.clear();
  dynamic_edge_count_ = 0U;
  authored_edge_count_ = 0U;
  node_count_ = 0U;
  formula_members_.clear();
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

void DepGraph::add_authored_dependencies(CellNodeId dependent, const std::vector<CellNodeId>& dependencies) {
  if (dependencies.empty()) {
    return;
  }
  constexpr DependencySource kSource = DependencySource::kAuthored;
  constexpr std::uint8_t kBit = source_bit(kSource);
  NodeEdges& own = edges_for(dependent);
  const std::size_t existing = own.out.size();
  own.out.reserve(existing + dependencies.size());
  const auto merge = [&](OutEdge& edge) {
    if ((edge.sources & kBit) == 0U) {
      note_source_added(Edge{dependent, edge.node}, kSource);
      edge.sources = static_cast<std::uint8_t>(edge.sources | kBit);
    }
  };
  if (existing <= kScannedOutEdges) {
    for (const CellNodeId dependency : dependencies) {
      const auto prefix_end = own.out.begin() + static_cast<std::ptrdiff_t>(existing);
      const auto pos = std::find_if(own.out.begin(), prefix_end,
                                    [dependency](const OutEdge& edge) { return edge.node == dependency; });
      if (pos != prefix_end) {
        merge(*pos);
      } else {
        link(own, dependent, dependency, kSource);
      }
    }
    return;
  }
  // Pairs already present only gain the bit, so they are merged first; the rest append in order.
  std::unordered_set<CellNodeId, CellNodeIdHash> pending(dependencies.begin(), dependencies.end());
  for (std::size_t i = 0; i < existing; ++i) {
    if (pending.erase(own.out[i].node) != 0U) {
      merge(own.out[i]);
    }
  }
  for (const CellNodeId dependency : dependencies) {
    if (pending.count(dependency) != 0U) {
      link(own, dependent, dependency, kSource);
    }
  }
}

bool DepGraph::is_known(CellNodeId node) const {
  return nodes_.count(node) != 0U;
}

DepGraph::NodeEdges& DepGraph::edges_for(CellNodeId node) {
  const auto [pos, inserted] = nodes_.try_emplace(node);
  if (inserted && !is_range_node(node)) {
    ++node_count_;
  }
  return pos->second;
}

void DepGraph::erase_if_isolated(NodeMap::iterator pos) {
  if (!pos->second.out.empty() || !pos->second.in.empty()) {
    return;
  }
  if (!is_range_node(pos->first)) {
    --node_count_;
  }
  nodes_.erase(pos);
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

void DepGraph::link(NodeEdges& own, CellNodeId dependent, CellNodeId dependency, DependencySource source) {
  own.out.push_back(OutEdge{dependency, source_bit(source)});
  edges_for(dependency).in.push_back(dependent);
  if (dependent == dependency) {
    ++self_edge_count_;
  }
  note_source_added(Edge{dependent, dependency}, source);
  note_revision_change();
}

void DepGraph::add_dependency_source(CellNodeId dependent, CellNodeId dependency, DependencySource source) {
  const std::uint8_t bit = source_bit(source);
  const auto pos = nodes_.find(dependent);
  if (pos != nodes_.end()) {
    if (const std::size_t at = out_position(pos->second, dependent, dependency); at != kNoEdge) {
      OutEdge* existing = &pos->second.out[at];
      if ((existing->sources & bit) == 0U) {
        note_source_added(Edge{dependent, dependency}, source);
        existing->sources = static_cast<std::uint8_t>(existing->sources | bit);
      }
      return;
    }
  }
  link(pos != nodes_.end() ? pos->second : edges_for(dependent), dependent, dependency, source);
}

bool DepGraph::remove_dependency_source(CellNodeId dependent, CellNodeId dependency, DependencySource source) {
  const std::uint8_t bit = source_bit(source);
  const auto pos = nodes_.find(dependent);
  if (pos == nodes_.end()) {
    return false;
  }
  std::vector<OutEdge>& out = pos->second.out;
  const std::size_t at = out_position(pos->second, dependent, dependency);
  if (at == kNoEdge || (out[at].sources & bit) == 0U) {
    return false;
  }
  OutEdge* existing = &out[at];
  note_source_removed(Edge{dependent, dependency}, source);
  existing->sources = static_cast<std::uint8_t>(existing->sources & static_cast<std::uint8_t>(~bit));
  if (existing->sources != 0U) {
    return false;
  }
  if (dependent == dependency) {
    --self_edge_count_;
  }
  out.erase(out.begin() + (existing - out.data()));
  // The dependency's record is already gone while `remove_node` detaches its readers.
  if (const auto target = nodes_.find(dependency); target != nodes_.end()) {
    target->second.in.erase(dependent);
    if (target != pos) {
      erase_if_isolated(target);
    }
  }
  erase_if_isolated(pos);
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
  stale.reserve(current_count);
  if (source == DependencySource::kSpillFootprint) {
    for (const Edge& edge : spill_footprint_edges_) {
      if (wanted.count(edge) == 0U) {
        stale.push_back(edge);
      }
    }
  } else if (source == DependencySource::kDynamicReference) {
    for (const auto& [dependent, dependencies] : dynamic_by_dependent_) {
      for (const CellNodeId dependency : dependencies) {
        if (wanted.count(Edge{dependent, dependency}) == 0U) {
          stale.emplace_back(dependent, dependency);
        }
      }
    }
  } else {
    for (const auto& [dependent, record] : nodes_) {
      for (const OutEdge& edge : record.out) {
        if ((edge.sources & bit) != 0U && wanted.count(Edge{dependent, edge.node}) == 0U) {
          stale.emplace_back(dependent, edge.node);
        }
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
  return (sources_of(dependent, dependency) & source_bit(source)) != 0U;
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
  constexpr std::uint8_t kDynamicBit = source_bit(DependencySource::kDynamicReference);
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
    add_dependency_source(dependent, dependency, DependencySource::kDynamicReference);
  }
  end_revision_batch();
  // Order is not part of the edge set: dynamic-only edges move to the tail in `desired` order without a revision bump.
  const auto pos = nodes_.find(dependent);
  if (pos == nodes_.end()) {
    return;
  }
  std::vector<OutEdge>& order = pos->second.out;
  // The other edges close up in their order; every dynamic-only edge is in `desired`, so the tail is refilled exactly.
  wanted.clear();
  auto next = order.begin();
  for (const OutEdge& edge : order) {
    if (edge.sources == kDynamicBit) {
      wanted.insert(edge.node);
    } else {
      *next++ = edge;
    }
  }
  for (const CellNodeId dependency : desired) {
    if (wanted.erase(dependency) != 0U) {
      *next++ = OutEdge{dependency, kDynamicBit};
    }
  }
}

std::vector<CellNodeId> DepGraph::dependencies_of_source(CellNodeId dependent, DependencySource source) const {
  std::vector<CellNodeId> owned;
  for (const OutEdge& edge : dependencies(dependent)) {
    if ((edge.sources & source_bit(source)) != 0U) {
      owned.push_back(edge.node);
    }
  }
  return owned;
}

void DepGraph::clear_dynamic_dependencies_of(CellNodeId dependent) {
  const auto pos = dynamic_by_dependent_.find(dependent);
  if (pos == dynamic_by_dependent_.end()) {
    return;
  }
  dynamic_by_dependent_.erase(pos);
  clear_outgoing_sources(dependent, source_bit(DependencySource::kDynamicReference));
}

bool DepGraph::is_dynamic_only_edge(CellNodeId dependent, CellNodeId dependency) const noexcept {
  return sources_of(dependent, dependency) == source_bit(DependencySource::kDynamicReference);
}

std::size_t DepGraph::out_position(const NodeEdges& own, CellNodeId dependent, CellNodeId dependency) const noexcept {
  if (own.out.size() > kScannedOutEdges) {
    const auto target = nodes_.find(dependency);
    if (target == nodes_.end()) {
      return kNoEdge;
    }
    const ReaderList& in = target->second.in;
    if (in.size() < own.out.size() && std::find(in.begin(), in.end(), dependent) == in.end()) {
      return kNoEdge;
    }
  }
  for (std::size_t i = 0; i < own.out.size(); ++i) {
    if (own.out[i].node == dependency) {
      return i;
    }
  }
  return kNoEdge;
}

std::uint8_t DepGraph::sources_of(CellNodeId dependent, CellNodeId dependency) const noexcept {
  const auto pos = nodes_.find(dependent);
  if (pos == nodes_.end()) {
    return 0U;
  }
  const std::size_t at = out_position(pos->second, dependent, dependency);
  return at == kNoEdge ? std::uint8_t{0U} : pos->second.out[at].sources;
}

void DepGraph::detach_reader(CellNodeId reader, CellNodeId node) {
  const auto pos = nodes_.find(reader);
  assert(pos != nodes_.end() && "an in-list entry names a recorded reader");
  std::vector<OutEdge>& out = pos->second.out;
  const auto edge = std::find_if(out.begin(), out.end(), [node](const OutEdge& e) { return e.node == node; });
  assert(edge != out.end() && "an in-list entry mirrors an out-edge");
  for (const DependencySource source : kAllSources) {
    if ((edge->sources & source_bit(source)) != 0U) {
      note_source_removed(Edge{reader, node}, source);
    }
  }
  out.erase(edge);
  erase_if_isolated(pos);
  note_revision_change();
}

void DepGraph::clear_outgoing_sources(CellNodeId dependent, std::uint8_t source_mask) {
  const auto pos = nodes_.find(dependent);
  if (pos == nodes_.end()) {
    return;
  }
  bool edge_set_changed = false;
  std::vector<OutEdge>& out = pos->second.out;
  for (OutEdge& edge : out) {
    const std::uint8_t removed_mask = static_cast<std::uint8_t>(edge.sources & source_mask);
    if (removed_mask == 0U) {
      continue;
    }
    for (const DependencySource source : kAllSources) {
      if ((removed_mask & source_bit(source)) != 0U) {
        note_source_removed(Edge{dependent, edge.node}, source);
      }
    }
    edge.sources = static_cast<std::uint8_t>(edge.sources & static_cast<std::uint8_t>(~removed_mask));
    if (edge.sources != 0U) {
      continue;
    }
    edge_set_changed = true;
    if (edge.node == dependent) {
      --self_edge_count_;
      pos->second.in.erase(dependent);
      continue;
    }
    // Targets are distinct, so each in-list is edited once; the out-list is compacted below.
    const auto target = nodes_.find(edge.node);
    assert(target != nodes_.end());
    target->second.in.erase(dependent);
    erase_if_isolated(target);
  }
  out.erase(std::remove_if(out.begin(), out.end(), [](const OutEdge& edge) { return edge.sources == 0U; }), out.end());
  erase_if_isolated(pos);
  if (edge_set_changed) {
    note_revision_change();
  }
}

void DepGraph::clear_dependencies_of(CellNodeId dependent) {
  const auto pos = nodes_.find(dependent);
  if (pos == nodes_.end() || pos->second.out.empty()) {
    return;
  }
  dynamic_by_dependent_.erase(dependent);
  clear_outgoing_sources(dependent, kAllSourceBits);
}

void DepGraph::remove_node(CellNodeId node) {
  begin_revision_batch();
  clear_dependencies_of(node);
  const auto pos = nodes_.find(node);
  if (pos == nodes_.end()) {
    end_revision_batch();
    return;
  }
  // Detach the in-list whole so no per-edge removal shifts a high-degree list.
  const ReaderList readers = std::exchange(pos->second.in, ReaderList{});
  erase_if_isolated(pos);
  for (const CellNodeId reader : readers) {
    detach_reader(reader, node);
  }
  end_revision_batch();
}

void DepGraph::rekey_cells(const CellRelocation& relocation, const std::vector<Edge>& moved) {
  relocate_formula_members(relocation);
  // The relocation is arithmetic, so a node's new key is computed where it is needed rather than looked up.
  const auto map = [&](CellNodeId node) {
    CellNodeId to = node;
    return relocation.relocate(to) ? to : node;
  };
  const auto is_moved = [&](CellNodeId node) { return map(node) != node; };
#ifndef NDEBUG
  {
    std::unordered_set<CellNodeId, CellNodeIdHash> listed;
    for (const Edge& entry : moved) {
      listed.insert(entry.first);
    }
    for (const auto& entry : nodes_) {
      CellNodeId to = entry.first;
      const bool kept = relocation.relocate(to);
      assert(kept && "a removed cell must be detached before the re-key");
      assert((to == entry.first || listed.count(entry.first) != 0U) && "the scan lists every moved record");
      (void)kept;
    }
    // Every stored edge is listed on both ends, so the records naming a moved node are its own and its neighbours'.
    std::map<std::pair<std::uint64_t, std::uint64_t>, long> balance;
    for (const auto& entry : nodes_) {
      for (const OutEdge& edge : entry.second.out) {
        ++balance[{cell_node_key(entry.first), cell_node_key(edge.node)}];
      }
      for (const CellNodeId reader : entry.second.in) {
        --balance[{cell_node_key(reader), cell_node_key(entry.first)}];
      }
    }
    assert(std::all_of(balance.begin(), balance.end(), [](const auto& edge) { return edge.second == 0; }) &&
           "every out-edge has its in-edge and back");
  }
#endif
  if (moved.empty()) {
    return;
  }
  begin_revision_batch();

  // A learned edge with a moved endpoint is dropped; its reader relearns it when it next runs.
  std::vector<Edge> learned;
  for (const auto& [reader, dependencies] : dynamic_by_dependent_) {
    const bool reader_moved = is_moved(reader);
    for (const CellNodeId dependency : dependencies) {
      if (reader_moved || is_moved(dependency)) {
        learned.emplace_back(reader, dependency);
      }
    }
  }
  for (const Edge& edge : learned) {
    (void)remove_dependency_source(edge.first, edge.second, DependencySource::kDynamicReference);
  }

  // Source bits travel with the out-edges; only the spill-footprint pair index is keyed by endpoint.
  std::vector<Edge> spill_moved;
  for (const Edge& edge : spill_footprint_edges_) {
    if (is_moved(edge.first) || is_moved(edge.second)) {
      spill_moved.push_back(edge);
    }
  }
  for (const Edge& edge : spill_moved) {
    spill_footprint_edges_.erase(edge);
  }
  for (const Edge& edge : spill_moved) {
    const bool inserted = spill_footprint_edges_.insert(Edge{map(edge.first), map(edge.second)}).second;
    assert(inserted);
    (void)inserted;
  }

  // Rewrite neighbour lists in place, which keeps their order, then move the records themselves. Each record a moved
  // node or one of its neighbours owns is rewritten once: mapping a list twice would move it twice. When the moved
  // records are a large share of the graph, one pass over every record beats gathering the neighbours.
  const auto rewrite = [&](NodeEdges& record) {
    for (OutEdge& edge : record.out) {
      edge.node = map(edge.node);
    }
    record.in.transform(map);
  };
  std::vector<NodeMap::node_type> detached;
  if (moved.size() * 4U >= nodes_.size()) {
    for (auto it = nodes_.begin(); it != nodes_.end();) {
      const auto next = std::next(it);
      rewrite(it->second);
      const CellNodeId to = map(it->first);
      if (to != it->first) {
        NodeMap::node_type record = nodes_.extract(it);
        record.key() = to;
        detached.push_back(std::move(record));
      }
      it = next;
    }
  } else {
    std::vector<CellNodeId> touched;
    for (const Edge& entry : moved) {
      const auto pos = nodes_.find(entry.first);
      if (pos == nodes_.end()) {
        continue;
      }
      touched.push_back(entry.first);
      for (const OutEdge& edge : pos->second.out) {
        touched.push_back(edge.node);
      }
      for (const CellNodeId reader : pos->second.in) {
        touched.push_back(reader);
      }
    }
    sort_unique_cell_ids(touched);
    for (const CellNodeId key : touched) {
      rewrite(nodes_.find(key)->second);
    }
    for (const Edge& entry : moved) {
      const auto pos = nodes_.find(entry.first);
      if (pos != nodes_.end()) {
        NodeMap::node_type record = nodes_.extract(pos);
        record.key() = entry.second;
        detached.push_back(std::move(record));
      }
    }
  }
  for (NodeMap::node_type& record : detached) {
    const bool inserted = nodes_.insert(std::move(record)).inserted;
    assert(inserted);
    (void)inserted;
  }
  note_revision_change();
  end_revision_batch();
}

DepGraph::CellRelocationScan DepGraph::scan_relocation(const CellRelocation& relocation) const {
  CellRelocationScan scan;
  for (const auto& entry : nodes_) {
    const CellNodeId node = entry.first;
    if (node.sheet_id != relocation.sheet_id) {
      continue;
    }
    CellNodeId to = node;
    if (!relocation.relocate(to)) {
      scan.removed.push_back(node);
    } else if (to != node) {
      scan.moved.emplace_back(node, to);
    }
  }
  // A member read only through its covering rectangles has no record.
  if (const std::set<std::uint64_t>* members = members_of_sheet(relocation.sheet_id)) {
    for (const std::uint64_t key : *members) {
      CellNodeId cell{relocation.sheet_id, static_cast<std::uint32_t>(key & 0xFFFFFFFFULL),
                      static_cast<std::uint32_t>(key >> 32U)};
      const CellNodeId at = cell;
      if (!relocation.relocate(cell) && nodes_.count(at) == 0U) {
        scan.removed.push_back(at);
      }
    }
  }
  return scan;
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
  const DependentList readers = dependents(node);
  return std::vector<CellNodeId>(readers.begin(), readers.end());
}

std::vector<CellNodeId> DepGraph::dependencies_of(CellNodeId node) const {
  std::vector<CellNodeId> nodes;
  for (const OutEdge edge : dependencies(node)) {
    nodes.push_back(edge.node);
  }
  return nodes;
}

DependencyList DepGraph::dependencies(CellNodeId node) const noexcept {
  if (range_index_ != nullptr && is_range_node(node)) {
    assert(nodes_.count(node) == 0U || nodes_.find(node)->second.out.empty());
    // A released id keeps a default rectangle, so it is read only while it has an owner.
    if (!range_index_->is_live(node.row)) {
      return {};
    }
    const CellRangeDependency& range = range_index_->range_of(node.row);
    const std::set<std::uint64_t>* members = members_of_sheet(range.sheet_id);
    if (members == nullptr) {
      return {};
    }
    return DependencyList(
        members, DependencyList::Box{range.sheet_id, range.row_first, range.col_first, range.row_last, range.col_last});
  }
  const auto pos = nodes_.find(node);
  if (pos == nodes_.end()) {
    return {};
  }
  return {pos->second.out.data(), pos->second.out.size()};
}

DependentList DepGraph::dependents(CellNodeId node) const {
  const auto pos = nodes_.find(node);
  const CellNodeId* first = pos == nodes_.end() ? nullptr : pos->second.in.begin();
  const std::size_t size = pos == nodes_.end() ? 0U : pos->second.in.size();
  if (range_index_ == nullptr || !is_formula_member(node)) {
    return {first, size};
  }
  std::vector<CellNodeId> readers;
  range_index_->for_each_range_covering(node, [&](std::uint32_t range_id) {
    if (readers.empty()) {
      readers.reserve(size + 1U);
      readers.assign(first, first + size);
    }
    readers.push_back(range_node(range_id));
  });
  if (readers.empty()) {
    return {first, size};
  }
  return DependentList(std::move(readers));
}

DependencyList::iterator DependencyList::begin() const noexcept {
  iterator it;
  if (members_ == nullptr) {
    it.stored_ = first_;
    return it;
  }
  it.members_ = members_;
  it.box_ = box_;
  it.member_ = members_->lower_bound(member_key(box_.row_first, box_.col_first));
  it.settle();
  return it;
}

DependencyList::iterator DependencyList::end() const noexcept {
  iterator it;
  if (members_ == nullptr) {
    it.stored_ = first_ + size_;
    return it;
  }
  it.members_ = members_;
  it.member_ = members_->end();
  return it;
}

OutEdge DependencyList::iterator::operator*() const noexcept {
  if (members_ == nullptr) {
    return *stored_;
  }
  return OutEdge{CellNodeId{box_.sheet_id, static_cast<std::uint32_t>(*member_ & 0xFFFFFFFFULL),
                            static_cast<std::uint32_t>(*member_ >> 32U)},
                 source_bit(DepGraph::DependencySource::kAuthored)};
}

DependencyList::iterator& DependencyList::iterator::operator++() noexcept {
  if (members_ == nullptr) {
    ++stored_;
    return *this;
  }
  ++member_;
  settle();
  return *this;
}

void DependencyList::iterator::settle() noexcept {
  // One ordered row interval per column of the box.
  while (member_ != members_->end()) {
    const auto col = static_cast<std::uint32_t>(*member_ >> 32U);
    const auto row = static_cast<std::uint32_t>(*member_ & 0xFFFFFFFFULL);
    if (col > box_.col_last) {
      member_ = members_->end();
      return;
    }
    if (row < box_.row_first) {
      member_ = members_->lower_bound(member_key(box_.row_first, col));
      continue;
    }
    if (row > box_.row_last) {
      if (col == box_.col_last) {
        member_ = members_->end();
        return;
      }
      member_ = members_->lower_bound(member_key(box_.row_first, col + 1U));
      continue;
    }
    return;
  }
}

void DepGraph::attach_range_index(const RangeDepIndex* index) noexcept {
  range_index_ = index;
}

const std::set<std::uint64_t>* DepGraph::members_of_sheet(std::uint16_t sheet_id) const noexcept {
  return tracks_formula_members(sheet_id) ? &formula_members_[sheet_id].cells : nullptr;
}

void DepGraph::seed_formula_members(std::uint16_t sheet_id, const std::vector<CellNodeId>& cells) {
  if (sheet_id >= formula_members_.size()) {
    formula_members_.resize(static_cast<std::size_t>(sheet_id) + 1U);
  }
  FormulaMembers& members = formula_members_[sheet_id];
  assert(!members.tracked && "a sheet's membership is seeded once");
  members.tracked = true;
  for (const CellNodeId cell : cells) {
    assert(cell.sheet_id == sheet_id);
    members.cells.insert(member_key(cell.row, cell.col));
  }
  note_revision_change();
}

void DepGraph::add_formula_member(CellNodeId cell) {
  if (tracks_formula_members(cell.sheet_id) &&
      formula_members_[cell.sheet_id].cells.insert(member_key(cell.row, cell.col)).second) {
    note_revision_change();
  }
}

void DepGraph::remove_formula_member(CellNodeId cell) {
  if (tracks_formula_members(cell.sheet_id) &&
      formula_members_[cell.sheet_id].cells.erase(member_key(cell.row, cell.col)) != 0U) {
    note_revision_change();
  }
}

bool DepGraph::is_formula_member(CellNodeId cell) const noexcept {
  if (is_range_node(cell)) {
    return false;
  }
  const std::set<std::uint64_t>* members = members_of_sheet(cell.sheet_id);
  return members != nullptr && members->count(member_key(cell.row, cell.col)) != 0U;
}

void DepGraph::relocate_formula_members(const CellRelocation& relocation) {
  if (!tracks_formula_members(relocation.sheet_id)) {
    return;
  }
  const auto map_member = [&](std::uint64_t key) -> std::optional<std::uint64_t> {
    CellNodeId cell{relocation.sheet_id, static_cast<std::uint32_t>(key & 0xFFFFFFFFULL),
                    static_cast<std::uint32_t>(key >> 32U)};
    if (!relocation.relocate(cell)) {
      return std::nullopt;
    }
    return member_key(cell.row, cell.col);
  };
  if (map_keys(formula_members_[relocation.sheet_id].cells, map_member)) {
    note_revision_change();
  }
}

bool closes_through_dynamic_edge(ComponentCells component, const DepGraph& graph) {
  // Dynamic-only edges are rare, so membership is only searched for them.
  for (const CellNodeId member : component) {
    for (const OutEdge& edge : graph.dependencies(member)) {
      if (edge.sources == source_bit(DepGraph::DependencySource::kDynamicReference) &&
          std::find(component.begin(), component.end(), edge.node) != component.end()) {
        return true;
      }
    }
  }
  return false;
}

bool DepGraph::rect_cell_depends_on(CellNodeId node, std::uint32_t row_first, std::uint32_t col_first,
                                    std::uint32_t row_last, std::uint32_t col_last) const {
  std::unordered_set<CellNodeId, CellNodeIdHash> seen;
  std::vector<CellNodeId> queue{node};
  seen.insert(node);
  for (std::size_t head = 0; head < queue.size(); ++head) {
    for (const CellNodeId dependent : dependents(queue[head])) {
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
  for (const auto& entry : nodes_) {
    out->insert(entry.first);
  }
}

}  // namespace formulon::eval
