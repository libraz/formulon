//
// Dependency graph used by the recalc engine. Tracks "this cell reads that
// cell" relationships across an entire workbook (i.e. the edges may span
// sheets) and answers the queries the recalc engine needs:
//
//   * "Which cells must be re-evaluated when X changes?"
//     -> `dependents_of(X)` — used to BFS-propagate dirtiness through a
//     cascade of formulas.
//   * "What does this formula read?" -> `dependencies_of(X)` — used when a
//     cell is rewritten (its old outgoing edges are dropped, its new ones
//     are added).
//   * "How do I evaluate the cells in an order that respects dependencies?"
//     -> `tarjan_scc_subset()` returns strongly connected components in
//     **reverse-topological order** (leaves first, roots last) so the
//     evaluator can run SCCs from inputs to outputs and detect cycles.
//
// The graph is intentionally minimal: nodes are just `CellNodeId`
// (sheet+row+col triples), and each node has one record holding its
// out-edges (with their source bits) and its in-edges. A compact
// rectangle watched by one or more formulas is a virtual range node (`range_node`) between its watchers and the formula
// cells inside it. N watchers cost N stored edges; the node's edges to the formulas inside are read from the sheet's
// formula membership, so they cost no storage.
//
// The implementation uses an iterative Tarjan to stay safe on the WASM
// stack (Excel's 1,048,576-row maximum makes deep call chains plausible
// in pathological inputs).

#ifndef FORMULON_EVAL_DEP_GRAPH_H_
#define FORMULON_EVAL_DEP_GRAPH_H_

#include <algorithm>
#include <cassert>
#include <cstddef>
#include <cstdint>
#include <iterator>
#include <optional>
#include <set>
#include <type_traits>
#include <unordered_map>
#include <unordered_set>
#include <utility>
#include <vector>

#include "utils/a1_ref.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/heap_budget.h"

namespace formulon::eval {

class RangeDepIndex;

/// Workbook-wide cell coordinate used as a vertex in the dependency graph.
///
/// `sheet_id` selects the sheet (assigned by the workbook), `row` is in
/// `[0, 1048576)`, and `col` is in `[0, 16384)`. The triple uniquely
/// identifies a cell across the entire workbook.
struct CellNodeId {
  std::uint16_t sheet_id = 0;
  std::uint32_t row = 0;
  std::uint32_t col = 0;

  friend bool operator==(CellNodeId lhs, CellNodeId rhs) noexcept {
    return lhs.sheet_id == rhs.sheet_id && lhs.row == rhs.row && lhs.col == rhs.col;
  }
  friend bool operator!=(CellNodeId lhs, CellNodeId rhs) noexcept { return !(lhs == rhs); }
};

/// Sheet id reserved for virtual range nodes. `Workbook::kMaxSheets` is
/// 0xFFFF, so real sheet indices stop at 0xFFFE and every evaluation loop's
/// `sheet_id >= sheet_count` guard already skips these nodes.
inline constexpr std::uint16_t kRangeNodeSheetId = 0xFFFFU;

/// The graph node standing for the interned compact rectangle `range_id`.
inline constexpr CellNodeId range_node(std::uint32_t range_id) noexcept {
  return CellNodeId{kRangeNodeSheetId, range_id, 0U};
}

/// Whether `node` is a virtual range node rather than a cell.
inline constexpr bool is_range_node(CellNodeId node) noexcept {
  return node.sheet_id == kRangeNodeSheetId;
}

static_assert(a1::kMaxCols <= 0x10000U, "a cell node key holds the column in 16 bits");

/// A node as one integer, sheet / column / row from the high bits down, so vertically adjacent cells differ only in
/// the low bits. A cell's column fits 16 bits and a range node's is 0.
inline std::uint64_t cell_node_key(CellNodeId node) noexcept {
  assert(node.col <= 0xFFFFU);
  return (static_cast<std::uint64_t>(node.sheet_id) << 48U) | (static_cast<std::uint64_t>(node.col) << 32U) | node.row;
}

/// The node `cell_node_key` packed.
inline constexpr CellNodeId cell_node_from_key(std::uint64_t key) noexcept {
  return CellNodeId{static_cast<std::uint16_t>(key >> 48U), static_cast<std::uint32_t>(key),
                    static_cast<std::uint32_t>((key >> 32U) & 0xFFFFU)};
}

/// Orders cells by sheet, then row, then column — Excel's top-left-first
/// calculation order, and the canonical order every pinned cell sequence
/// in the recalc path is emitted in.
///
/// A named type rather than a lambda at each call site: the four places
/// that need this order would otherwise each instantiate their own copy of
/// the sort body.
struct CellNodeIdOrder {
  bool operator()(CellNodeId lhs, CellNodeId rhs) const noexcept {
    if (lhs.sheet_id != rhs.sheet_id) {
      return lhs.sheet_id < rhs.sheet_id;
    }
    if (lhs.row != rhs.row) {
      return lhs.row < rhs.row;
    }
    return lhs.col < rhs.col;
  }
};

/// Relocation of one sheet's cells by a structural edit. `apply(context, row, col)` moves the coordinates in
/// place and returns false when the edit removes the cell. It must be injective on the cells it keeps.
struct CellRelocation {
  std::uint16_t sheet_id = 0;
  bool (*apply)(const void* context, std::uint32_t& row, std::uint32_t& col) noexcept = nullptr;
  const void* context = nullptr;

  /// Moves `node` in place; false when it is removed. Cells on other sheets and range nodes stay.
  bool relocate(CellNodeId& node) const noexcept {
    return node.sheet_id != sheet_id || apply(context, node.row, node.col);
  }
};

/// Re-keys `keys`, any standard set or map: `map_key(key)` returns the key's new value, or no value to erase it.
/// Moving keys are all detached before any lands, so a key may take another's old slot. `map_key` must be injective on
/// the keys it keeps. Returns whether any key changed.
template <typename Keyed, typename MapKey>
bool map_keys(Keyed& keys, MapKey&& map_key) {
  using Key = typename Keyed::key_type;
  constexpr bool kIsSet = std::is_same<Key, typename Keyed::value_type>::value;
  const auto key_of = [](const typename Keyed::value_type& value) -> const Key& {
    if constexpr (kIsSet) {
      return value;
    } else {
      return value.first;
    }
  };
  bool changed = false;
  Keyed moved;
  for (auto it = keys.begin(); it != keys.end();) {
    const std::optional<Key> to = map_key(key_of(*it));
    if (!to) {
      it = keys.erase(it);
      changed = true;
      continue;
    }
    if (*to == key_of(*it)) {
      ++it;
      continue;
    }
    typename Keyed::node_type node = keys.extract(it++);
    if constexpr (kIsSet) {
      node.value() = *to;
    } else {
      node.key() = *to;
    }
    moved.insert(std::move(node));
    changed = true;
  }
  keys.merge(moved);
  assert(moved.empty() && "a relocation must be injective on the keys it keeps");
  return changed;
}

/// The key of a cell in an ordered set of one sheet's cells, by column then row: the packing of the sheet's
/// formula-cell index.
constexpr std::uint64_t member_key(std::uint32_t row, std::uint32_t col) noexcept {
  return (static_cast<std::uint64_t>(col) << 32U) | row;
}

/// Moves and erases the `member_key`s of `relocation`'s sheet; returns whether any changed.
bool relocate_member_keys(std::set<std::uint64_t>& keys, const CellRelocation& relocation);

/// `map_keys` over a container keyed by `CellNodeId`, moving and erasing keys as `relocation` does.
template <typename Keyed>
bool relocate_keys(Keyed& keys, const CellRelocation& relocation) {
  return map_keys(keys, [&](CellNodeId node) -> std::optional<CellNodeId> {
    if (!relocation.relocate(node)) {
      return std::nullopt;
    }
    return node;
  });
}

/// Hash for `CellNodeId` suitable for `std::unordered_map` /
/// `std::unordered_set`. Column-major packing: distinct for every sheet cell,
/// and a run of rows down one column lands in consecutive buckets.
/// No caller may depend on the resulting iteration order.
struct CellNodeIdHash {
  static constexpr unsigned kRowBits = 20U;
  static constexpr unsigned kColBits = 14U;

  std::size_t operator()(CellNodeId node) const noexcept {
    const std::uint64_t packed = static_cast<std::uint64_t>(node.row) +
                                 (static_cast<std::uint64_t>(node.col) << kRowBits) +
                                 (static_cast<std::uint64_t>(node.sheet_id) << (kRowBits + kColBits));
    return static_cast<std::size_t>(packed ^ (packed >> 32U));
  }
};

/// One out-edge: the dependency and the mask of `DepGraph::DependencySource`
/// bits that own the pair. The mask is never zero.
struct OutEdge {
  CellNodeId node;
  std::uint8_t sources;
};

/// A node's out-edges. A cell's are its stored edges; a range node's are the
/// formula cells inside its rectangle, read from the sheet's formula
/// membership as authored edges, in column-major address order. Iterating
/// copies no list, so a walk may hold one per frame. Valid until the graph or
/// its range index is mutated.
class DependencyList {
 public:
  /// The rectangle a range node's member walk is bounded by.
  struct Box {
    std::uint16_t sheet_id = 0U;
    std::uint32_t row_first = 0U;
    std::uint32_t col_first = 0U;
    std::uint32_t row_last = 0U;
    std::uint32_t col_last = 0U;
  };
  using MemberSet = std::set<std::uint64_t>;

  class iterator {
   public:
    using iterator_category = std::input_iterator_tag;
    using value_type = OutEdge;
    using difference_type = std::ptrdiff_t;
    using pointer = void;
    using reference = OutEdge;

    iterator() noexcept = default;
    OutEdge operator*() const noexcept;
    iterator& operator++() noexcept;
    bool operator==(const iterator& other) const noexcept {
      return members_ == nullptr ? stored_ == other.stored_ : member_ == other.member_;
    }
    bool operator!=(const iterator& other) const noexcept { return !(*this == other); }

   private:
    friend class DependencyList;
    /// Advances `member_` to the next member inside `box_`, or to the end.
    void settle() noexcept;

    const OutEdge* stored_ = nullptr;
    const MemberSet* members_ = nullptr;
    MemberSet::const_iterator member_;
    Box box_;
  };

  DependencyList() noexcept = default;
  DependencyList(const OutEdge* first, std::size_t size) noexcept : first_(first), size_(size) {}
  DependencyList(const MemberSet* members, const Box& box) noexcept : members_(members), box_(box) {}

  iterator begin() const noexcept;
  iterator end() const noexcept;
  bool empty() const noexcept { return begin() == end(); }

 private:
  const OutEdge* first_ = nullptr;
  std::size_t size_ = 0U;
  const MemberSet* members_ = nullptr;
  Box box_;
};

/// A node's in-edges: the cells that read it in insertion order, then, for a
/// formula cell inside watched rectangles, those rectangles' range nodes in the
/// range index's band order. Borrows the stored list unless rectangles are
/// added, in which case it owns a copy. A borrowed list is valid until the
/// graph is mutated.
class DependentList {
 public:
  DependentList() noexcept = default;
  DependentList(const CellNodeId* first, std::size_t size) noexcept : first_(first), size_(size) {}
  /// Owns `cells`, which must not be empty.
  explicit DependentList(std::vector<CellNodeId> cells) noexcept : owned_(std::move(cells)) {}

  const CellNodeId* begin() const noexcept { return owned_.empty() ? first_ : owned_.data(); }
  const CellNodeId* end() const noexcept { return begin() + size(); }
  std::size_t size() const noexcept { return owned_.empty() ? size_ : owned_.size(); }
  bool empty() const noexcept { return size() == 0U; }
  CellNodeId operator[](std::size_t i) const noexcept { return begin()[i]; }

 private:
  const CellNodeId* first_ = nullptr;
  std::size_t size_ = 0U;
  std::vector<CellNodeId> owned_;
};

/// Read-only view of one strongly connected component's members, in address
/// order. Views into a `ComponentList` stay valid until the list changes.
class ComponentCells {
 public:
  ComponentCells() noexcept = default;
  ComponentCells(const CellNodeId* first, std::size_t size) noexcept : first_(first), size_(size) {}
  ComponentCells(const std::vector<CellNodeId>& cells) noexcept  // NOLINT(google-explicit-constructor)
      : first_(cells.data()), size_(cells.size()) {}

  const CellNodeId* begin() const noexcept { return first_; }
  const CellNodeId* end() const noexcept { return first_ + size_; }
  std::size_t size() const noexcept { return size_; }
  bool empty() const noexcept { return size_ == 0U; }
  CellNodeId front() const noexcept { return *first_; }
  CellNodeId operator[](std::size_t i) const noexcept { return first_[i]; }

 private:
  const CellNodeId* first_ = nullptr;
  std::size_t size_ = 0U;
};

/// Components laid end to end in one array, in evaluation order.
class ComponentList {
 public:
  class const_iterator {
   public:
    using iterator_category = std::input_iterator_tag;
    using value_type = ComponentCells;
    using difference_type = std::ptrdiff_t;
    using pointer = void;
    using reference = ComponentCells;

    const_iterator(const ComponentList* list, std::size_t index) noexcept : list_(list), index_(index) {}
    ComponentCells operator*() const noexcept { return (*list_)[index_]; }
    const_iterator& operator++() noexcept {
      ++index_;
      return *this;
    }
    bool operator==(const const_iterator& other) const noexcept { return index_ == other.index_; }
    bool operator!=(const const_iterator& other) const noexcept { return index_ != other.index_; }

   private:
    const ComponentList* list_;
    std::size_t index_;
  };

  std::size_t size() const noexcept { return ends_.size(); }
  bool empty() const noexcept { return ends_.empty(); }
  /// Members across every component.
  std::size_t member_count() const noexcept { return cells_.size(); }
  ComponentCells operator[](std::size_t i) const noexcept {
    const std::size_t first = i == 0U ? 0U : ends_[i - 1U];
    return ComponentCells(cells_.data() + first, ends_[i] - first);
  }
  const_iterator begin() const noexcept { return const_iterator(this, 0U); }
  const_iterator end() const noexcept { return const_iterator(this, ends_.size()); }

  void reserve(std::size_t components, std::size_t cells) {
    ends_.reserve(components);
    cells_.reserve(cells);
  }
  /// Appends `component` as the last component.
  void push_back(ComponentCells component) {
    cells_.insert(cells_.end(), component.begin(), component.end());
    ends_.push_back(cells_.size());
  }

 private:
  std::vector<CellNodeId> cells_;
  // One past the last member of each component.
  std::vector<std::size_t> ends_;
};

/// Sparse directed graph of cell-to-cell dependencies.
///
/// Each node's record holds its out-edges, to the cells it reads (its
/// dependencies), and its in-edges, from the cells that read it (its
/// dependents). Both lists keep insertion order; a pair's source bits live
/// on the dependent's out-edge only.
///
/// Formula membership: on every sheet where a compact rectangle was interned,
/// the graph keeps the cells holding formula text (a formula that failed to
/// parse included). A range node's edges to the members inside its rectangle,
/// and so a member's in-edges from the range nodes covering it, are not stored:
/// `dependencies` and `dependents` derive them from membership and the attached
/// range index.
///
/// This class is **not** thread-safe; the recalc engine drives mutation
/// from a single thread (locking will be layered on top by the scheduler
/// in a later phase).
class DepGraph {
 public:
  /// The source of a directed dependency edge. Authored edges come from a
  /// formula's static dependency extraction; spill-footprint edges are
  /// derived from committed dynamic-array geometry; dynamic-reference edges
  /// record the cells an OFFSET / INDIRECT resolved to when the formula last
  /// ran. All sources share one union adjacency pair.
  enum class DependencySource : std::uint8_t {
    kAuthored = 1U,
    kSpillFootprint = 2U,
    kDynamicReference = 4U,
  };

  using Edge = std::pair<CellNodeId, CellNodeId>;

  using OutEdge = eval::OutEdge;

  /// Source-level changes made by `replace_spill_dependencies`. These contain
  /// pairs whose source bit changed, even when another source keeps the
  /// pair in the union adjacency.
  struct DependencyDelta {
    std::vector<Edge> added;
    std::vector<Edge> removed;
  };

  DepGraph() = default;

  // Move-only.
  DepGraph(const DepGraph&) = delete;
  DepGraph& operator=(const DepGraph&) = delete;
  DepGraph(DepGraph&&) noexcept = default;
  DepGraph& operator=(DepGraph&&) noexcept = default;
  ~DepGraph() = default;

  /// Records that `dependent` reads `dependency` (i.e. an edge
  /// `dependent -> dependency` in the forward graph and the symmetric
  /// reverse edge). Idempotent: registering the same pair twice leaves the
  /// adjacency lists unchanged.
  void add_dependency(CellNodeId dependent, CellNodeId dependency);

  /// `add_dependency(dependent, d)` for each `d` of `dependencies` in order,
  /// with one lookup of `dependent`. `dependencies` holds no repeats.
  void add_authored_dependencies(CellNodeId dependent, const std::vector<CellNodeId>& dependencies);

  /// Replaces all spill-footprint edges with `desired`. The operation is
  /// idempotent and preserves a union adjacency when an edge has multiple
  /// source bits. `added` identifies newly acquired source ownership, which
  /// is useful for scheduling a targeted recalc wave.
  DependencyDelta replace_spill_dependencies(const std::vector<Edge>& desired);

  /// Replaces one dependent's dynamic-reference edges as a set, so an
  /// unchanged read set does not change the graph revision. Edges only this
  /// source owns end the forward list in `desired` order.
  void replace_dynamic_dependencies(CellNodeId dependent, const std::vector<CellNodeId>& desired);

  /// Clears all edges and provenance while retaining the monotonic revision.
  void clear() noexcept;

  /// Coalesces graph changes in one owning operation into one revision bump.
  void begin_revision_batch() noexcept { ++revision_batch_depth_; }
  void end_revision_batch() noexcept;

  /// Returns the dependency neighbors owned by `source`.
  std::vector<CellNodeId> dependencies_of_source(CellNodeId dependent, DependencySource source) const;

  /// Returns whether the edge currently carries `source` provenance.
  bool has_dependency_source(CellNodeId dependent, CellNodeId dependency, DependencySource source) const noexcept;

  /// Returns the number of directed pairs carrying `source` provenance.
  /// This is maintained incrementally and is useful to skip a spill snapshot
  /// when no compact-range watcher or spill-owned edge exists.
  std::size_t source_edge_count(DependencySource source) const noexcept;

  /// Returns whether at least one edge carries `source` provenance.
  bool has_source_edges(DependencySource source) const noexcept { return source_edge_count(source) != 0U; }

  /// Drops the dynamic-reference provenance of every outgoing edge of
  /// `dependent`; a pair another source also owns stays in the adjacency.
  void clear_dynamic_dependencies_of(CellNodeId dependent);

  /// Whether `dependent` owns at least one dynamic-reference edge.
  bool has_dynamic_dependencies(CellNodeId dependent) const noexcept {
    return dynamic_by_dependent_.count(dependent) != 0U;
  }

  /// Whether the pair exists only because of a dynamic-reference read.
  bool is_dynamic_only_edge(CellNodeId dependent, CellNodeId dependency) const noexcept;

  /// Drops every outgoing edge of `dependent`.
  ///
  /// Both the out-edges of `dependent` and the matching in-edges on each
  /// former dependency are erased, so calling
  /// `dependents_of(d)` afterwards no longer reports `dependent` for any
  /// `d` that `dependent` previously read. The reverse edges *into*
  /// `dependent` (i.e. who reads `dependent`) are left intact — call
  /// `remove_node` if the node itself is going away.
  void clear_dependencies_of(CellNodeId dependent);

  /// Moves every cell node `relocation` relocates to its new key, keeping each edge's provenance and every
  /// adjacency order. Dynamic-reference provenance on an edge touching a moved node is dropped, since its reader
  /// relearns it when it next runs. Cells the relocation removes must have no edges left. `moved` is the list
  /// `scan_relocation` read before those cells were removed.
  void rekey_cells(const CellRelocation& relocation, const std::vector<Edge>& moved);

  /// What `relocation` does to the graph's cells, read in one pass.
  struct CellRelocationScan {
    /// Cells with an edge that the relocation removes, in no particular order.
    std::vector<CellNodeId> removed;
    /// Each cell record the relocation keeps but moves, paired with its new key.
    std::vector<Edge> moved;
  };

  /// Reads which cells `relocation` removes and which it moves. Removing the `removed` cells keeps `moved` valid.
  CellRelocationScan scan_relocation(const CellRelocation& relocation) const;

  /// Drops the dynamic-reference provenance of every edge, as `clear_dynamic_dependencies_of` does per reader.
  void clear_all_dynamic_dependencies();

  /// Removes `node` from the graph entirely.
  ///
  /// Drops all of `node`'s outgoing and incoming edges and erases its
  /// record. Safe to call on a node that has never been
  /// touched (no-op).
  void remove_node(CellNodeId node);

  /// Returns the cells that read `node`, in insertion order.
  std::vector<CellNodeId> dependents_of(CellNodeId node) const;

  /// Returns the cells that `node` reads, in insertion order.
  std::vector<CellNodeId> dependencies_of(CellNodeId node) const;

  /// Out-edges of `node`, with their source bits; see `DependencyList`.
  DependencyList dependencies(CellNodeId node) const noexcept;

  /// In-edges of `node` (the cells and range nodes that read it); see
  /// `DependentList`.
  DependentList dependents(CellNodeId node) const;

  /// Whether a cell other than `node`, on `node`'s sheet and inside rows
  /// `row_first..row_last` x columns `col_first..col_last`, reads `node`
  /// directly or transitively. For a formula at `node` that reads exactly
  /// that rectangle, this is whether its cycle has a member besides itself.
  bool rect_cell_depends_on(CellNodeId node, std::uint32_t row_first, std::uint32_t col_first, std::uint32_t row_last,
                            std::uint32_t col_last) const;

  /// Computes the strongly connected components of the induced subgraph
  /// containing only `nodes`, with an iterative Tarjan algorithm. Edges to
  /// cells outside the set are ignored, so incremental recalc stays
  /// proportional to its dirty closure. Every supplied node is emitted,
  /// including nodes with no recorded edges.
  ///
  /// SCCs are emitted in **reverse-topological order** (a component appears
  /// before any component that reads it is emitted... see below) with cells
  /// in address order inside a component. A multi-cell SCC is a cycle; a
  /// self-loop on `X` yields the singleton `{X}`, so callers flag self-loops
  /// through `dependencies_of(X)`. Complexity: O(V + E).
  ///
  /// `nodes` holds no repeats; the emitted order does not depend on its order.
  ComponentList tarjan_scc_subset(const std::vector<CellNodeId>& nodes) const;

  /// Whether any directed cycle (a self-loop included) exists. Visits every
  /// node, adding their count to `*visited`; materialises no components.
  bool has_cycle(std::uint64_t* visited) const;

  /// Refuses with `kOutOfMemory` when the heap cannot hold `has_cycle`'s walk of the whole graph.
  Expected<void, Error> check_room_for_cycle_walk() const;

  /// What `tarjan_scc_subset` over `nodes` nodes requests, with the set they were collected in beside it.
  static HeapBlocks blocks_for_components(std::size_t nodes);

  /// Nodes with at least one edge, range nodes included.
  std::size_t record_count() const noexcept { return nodes_.size(); }

  /// Adds every node with an incoming or outgoing edge, including range nodes.
  void collect_nodes(std::unordered_set<CellNodeId, CellNodeIdHash>* out) const;

  /// Number of cells with at least one outgoing or incoming edge; virtual
  /// range nodes are not counted. O(1) — backed by a counter kept in sync
  /// by every mutator.
  std::size_t node_count() const noexcept { return node_count_; }

  /// Revision of the union edge set and formula registration history.
  std::uint64_t revision() const noexcept { return revision_; }

  /// Advances the revision for a formula registration or unregistration,
  /// including a formula with no graph edges.
  void advance_revision() noexcept { note_revision_change(); }

  /// Whether the graph has no recorded edges.
  bool empty() const noexcept { return nodes_.empty(); }

  /// Whether any node depends on itself directly. O(1).
  bool has_self_edges() const noexcept { return self_edge_count_ != 0U; }

  /// Attaches the index whose interned rectangles the range nodes stand for. Without one the graph reports no
  /// implicit edges.
  void attach_range_index(const RangeDepIndex* index) noexcept;

  /// Whether formula membership is kept for `sheet_id`.
  bool tracks_formula_members(std::uint16_t sheet_id) const noexcept {
    return sheet_id < formula_members_.size() && formula_members_[sheet_id].tracked;
  }

  /// Starts keeping membership for `sheet_id`, whose formula cells are `cells`.
  void seed_formula_members(std::uint16_t sheet_id, const std::vector<CellNodeId>& cells);

  /// Records that `cell` holds formula text; a no-op on a sheet without membership.
  void add_formula_member(CellNodeId cell);

  /// Records that `cell` no longer holds formula text.
  void remove_formula_member(CellNodeId cell);

  /// Whether `cell` is a formula member of its sheet.
  bool is_formula_member(CellNodeId cell) const noexcept;

 private:
  using AdjacencyMap = std::unordered_map<CellNodeId, std::vector<CellNodeId>, CellNodeIdHash>;

  /// The cells that read a node, in insertion order. Removing the first or the last costs the same however many there
  /// are, so clearing or refilling a block of formulas that share a precedent stays linear.
  class ReaderList {
   public:
    const CellNodeId* begin() const noexcept { return cells_.data() + head_; }
    const CellNodeId* end() const noexcept { return cells_.data() + cells_.size(); }
    std::size_t size() const noexcept { return cells_.size() - head_; }
    bool empty() const noexcept { return cells_.size() == head_; }
    void push_back(CellNodeId reader) { cells_.push_back(reader); }
    /// Removes the first `reader`; no-op when absent.
    void erase(CellNodeId reader);
    /// Replaces each reader with `fn` of it.
    template <typename Fn>
    void transform(const Fn& fn) {
      std::transform(cells_.begin() + static_cast<std::ptrdiff_t>(head_), cells_.end(),
                     cells_.begin() + static_cast<std::ptrdiff_t>(head_), fn);
    }

   private:
    std::vector<CellNodeId> cells_;
    std::size_t head_ = 0;  // Removed entries before the first reader.
  };

  /// A node's adjacency in both directions, each in insertion order.
  struct NodeEdges {
    std::vector<OutEdge> out;
    ReaderList in;
  };
  using NodeMap = std::unordered_map<CellNodeId, NodeEdges, CellNodeIdHash>;

  /// Whether `node` has any recorded edge, in either direction.
  bool is_known(CellNodeId node) const;
  /// The record of `node`, created (and counted) when absent.
  NodeEdges& edges_for(CellNodeId node);
  /// Erases the record at `pos` (and uncounts it) once both its lists are empty.
  void erase_if_isolated(NodeMap::iterator pos);
  /// Appends the new pair `dependent -> dependency` owned by `source`; `own` is the dependent's record.
  void link(NodeEdges& own, CellNodeId dependent, CellNodeId dependency, DependencySource source);
  /// Updates the per-source counters and indexes for a provenance bit newly set on `edge`.
  void note_source_added(const Edge& edge, DependencySource source);
  /// Updates the per-source counters and indexes for a provenance bit cleared from `edge`.
  void note_source_removed(const Edge& edge, DependencySource source);

  /// Reorders `sccs` by Kahn layer, each layer sorted by lowest member
  /// address; `layers` holds the layer of each component.
  static ComponentList canonical_component_order(const ComponentList& sccs, const std::vector<std::uint32_t>& layers);

  void add_dependency_source(CellNodeId dependent, CellNodeId dependency, DependencySource source);
  bool remove_dependency_source(CellNodeId dependent, CellNodeId dependency, DependencySource source);
  /// Removes the source bits in `source_mask` from every outgoing edge of
  /// `dependent`, then compacts its out-edges once.
  void clear_outgoing_sources(CellNodeId dependent, std::uint8_t source_mask);
  void note_revision_change() noexcept;
  /// Index of `dependent -> dependency` in `own.out` (the dependent's record), or `kNoEdge`. A long out list
  /// is first ruled out through the dependency's shorter in list, so a range node's fan-out is not scanned
  /// for a new pair.
  std::size_t out_position(const NodeEdges& own, CellNodeId dependent, CellNodeId dependency) const noexcept;
  /// Source mask of `dependent -> dependency`; zero when there is no such edge.
  std::uint8_t sources_of(CellNodeId dependent, CellNodeId dependency) const noexcept;
  /// Drops `reader -> node` with every source bit while `remove_node` holds `node`'s detached in list.
  void detach_reader(CellNodeId reader, CellNodeId node);
  static constexpr std::size_t kNoEdge = static_cast<std::size_t>(-1);

  /// One sheet's formula cells, keyed `(col << 32) | row`, kept once `tracked`.
  struct FormulaMembers {
    bool tracked = false;
    std::set<std::uint64_t> cells;
  };
  /// The members of `sheet_id`, or null when that sheet keeps none.
  const std::set<std::uint64_t>* members_of_sheet(std::uint16_t sheet_id) const noexcept;
  /// Moves the members of the relocated sheet in place, dropping the cells it removes.
  void relocate_formula_members(const CellRelocation& relocation);

  /// Hash for an ordered pair of `CellNodeId`s, keying the spill-footprint
  /// pair index. Combines the two component
  /// hashes with a boost-style mix so swapping the endpoints produces a
  /// different hash (the relation is asymmetric: `a -> b` is a
  /// different edge from `b -> a`). The golden-ratio constant is sized
  /// to `size_t` so the WASM 32-bit build stays warning-clean alongside
  /// the 64-bit native build.
  struct EdgeHash {
    std::size_t operator()(const std::pair<CellNodeId, CellNodeId>& edge) const noexcept {
      const std::size_t h1 = CellNodeIdHash{}(edge.first);
      const std::size_t h2 = CellNodeIdHash{}(edge.second);
      // Boost's `hash_combine` mix: stable, well-known, no platform
      // dependence on hash strength. The golden-ratio constant is
      // truncated to whatever `size_t` can hold (32 bits on WASM, 64
      // bits on native) — the mix is still avalanche-correct.
      constexpr std::size_t kGolden = static_cast<std::size_t>(0x9e3779b97f4a7c15ULL);
      return h1 ^ (h2 + kGolden + (h1 << 6) + (h1 >> 2));
    }
  };

  // One record per node with at least one edge; a record is erased once
  // both its lists are empty. A pair is removed only when its out-edge's
  // source mask reaches zero.
  NodeMap nodes_;
  // Spill-footprint pairs have their own index so a replacement scans only
  // derived ownership, never authored/static edges. The set contains every
  // pair whose source mask carries kSpillFootprint, including pairs that
  // also carry kAuthored.
  std::unordered_set<Edge, EdgeHash> spill_footprint_edges_;
  // Dynamic-reference pairs grouped by dependent, so a reader's learned
  // edges are replaced without scanning the whole edge index.
  AdjacencyMap dynamic_by_dependent_;
  std::size_t dynamic_edge_count_ = 0U;
  // Authored ownership is counted separately so `source_edge_count` stays
  // O(1) for both source kinds; unlike spill ownership it does not need a
  // replacement iteration index.
  std::size_t authored_edge_count_ = 0U;
  // The most nodes `has_cycle` can reach. A formula member read only through a covering rectangle has no record but is
  // reached through its range node.
  std::size_t reachable_nodes() const noexcept;

  // Edges whose two ends are the same node.
  std::size_t self_edge_count_ = 0U;
  // Records in `nodes_` that are not range nodes, kept in sync by
  // `edges_for` / `erase_if_isolated` so `node_count()` stays O(1).
  std::size_t node_count_ = 0;
  std::uint64_t revision_ = 0;
  std::size_t revision_batch_depth_ = 0;
  bool revision_batch_changed_ = false;
  // Indexed by sheet id; a sheet keeps membership from the first compact rectangle interned on it.
  std::vector<FormulaMembers> formula_members_;
  const RangeDepIndex* range_index_ = nullptr;
};

/// Sorts `cells` into `CellNodeIdOrder`. The one sort of bare cell-id vectors; equal ids are identical.
void sort_cell_ids(std::vector<CellNodeId>& cells);

/// `sort_cell_ids`, then drops repeated cells.
void sort_unique_cell_ids(std::vector<CellNodeId>& cells);

/// Whether `cells`, sorted by `sort_cell_ids`, holds `cell`.
bool sorted_cells_contain(const std::vector<CellNodeId>& cells, CellNodeId cell);

/// Returns whether an SCC is a real cycle: two or more nodes, or a
/// singleton whose sole cell has a self-dependency.
bool is_cyclic_component(ComponentCells component, const DepGraph& graph) noexcept;

/// Returns whether a cyclic `component` closes through an edge that exists
/// only because of a dynamic-reference read.
bool closes_through_dynamic_edge(ComponentCells component, const DepGraph& graph);

/// The positions of `components`, a condensation of `graph`, in layers: each component reads only components of
/// earlier layers, and a layer is in ascending order, the order a serial walk takes it in. Edges that leave the list
/// are ignored.
std::vector<std::vector<std::size_t>> component_layers(const ComponentList& components, const DepGraph& graph);

/// Returns the cell members of an SCC, dropping virtual range nodes, which
/// have nothing to evaluate.
std::vector<CellNodeId> cells_of_component(ComponentCells component);

}  // namespace formulon::eval

#endif  // FORMULON_EVAL_DEP_GRAPH_H_
