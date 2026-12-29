//
// Implementation of `run_iterative_solve_impl`. See `iterative_solver.h`
// for the public contract and the design rationale.

#include "eval/iterative_solver.h"

#include <algorithm>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <functional>
#include <limits>
#include <numeric>
#include <queue>
#include <unordered_map>
#include <unordered_set>
#include <utility>
#include <vector>

#include "eval/dep_graph.h"
#include "utils/index_sort.h"
#include "value.h"

namespace formulon::eval {
namespace {

// A Value may borrow the evaluator's per-pass Arena, so the baseline keeps an
// owned copy of what the stop test reads: the scalar, or each element of an
// array. Text only needs its kind, since a text change counts nothing.
struct ConvergenceSnapshot {
  ValueKind kind = ValueKind::Blank;
  // Non-text scalar kinds are copied by value; never populated for Text, Ref or Lambda.
  Value scalar = Value::blank();
  std::uint32_t rows = 0U;
  std::uint32_t cols = 0U;
  // Array elements, row-major, under the same rule as `scalar`.
  std::vector<ConvergenceSnapshot> elements;
  bool comparable = true;

  static ConvergenceSnapshot capture(const Value& value) {
    ConvergenceSnapshot snapshot;
    snapshot.kind = value.kind();
    switch (snapshot.kind) {
      case ValueKind::Blank:
      case ValueKind::Number:
      case ValueKind::Bool:
      case ValueKind::Error:
      case ValueKind::Picture:
        snapshot.scalar = value;
        break;
      case ValueKind::Text:
        break;
      case ValueKind::Array: {
        const ArrayValue* array = value.as_array();
        if (array == nullptr) {
          snapshot.comparable = false;
          break;
        }
        snapshot.rows = array->rows;
        snapshot.cols = array->cols;
        const std::size_t count = static_cast<std::size_t>(array->rows) * array->cols;
        snapshot.elements.reserve(count);
        for (std::size_t i = 0; i < count; ++i) {
          snapshot.elements.push_back(array->cells[i].kind() == ValueKind::Array
                                          ? ConvergenceSnapshot{ValueKind::Array, Value::blank(), 0U, 0U, {}, false}
                                          : capture(array->cells[i]));
        }
        break;
      }
      case ValueKind::Ref:
      case ValueKind::Lambda:
        snapshot.comparable = false;
        break;
    }
    return snapshot;
  }
};

// The stop test's change between two snapshots: the absolute difference of two
// numbers, the largest element change of two arrays of one shape, and nothing
// for two texts or two equal scalars. A kind or shape change, differing
// non-number scalars, NaN, and Ref/Lambda results count +infinity.
double abs_delta(const ConvergenceSnapshot& prev, const ConvergenceSnapshot& curr) noexcept {
  constexpr double kInfinite = std::numeric_limits<double>::infinity();
  if (!prev.comparable || !curr.comparable || prev.kind != curr.kind) {
    return kInfinite;
  }
  switch (curr.kind) {
    case ValueKind::Blank:
    case ValueKind::Bool:
    case ValueKind::Error:
    case ValueKind::Picture:
      return (prev.scalar == curr.scalar) ? 0.0 : kInfinite;
    case ValueKind::Number: {
      const double prev_num = prev.scalar.as_number();
      const double curr_num = curr.scalar.as_number();
      if (std::isnan(prev_num) || std::isnan(curr_num)) {
        return kInfinite;
      }
      return std::fabs(curr_num - prev_num);
    }
    case ValueKind::Text:
      return 0.0;
    case ValueKind::Array: {
      if (prev.rows != curr.rows || prev.cols != curr.cols) {
        return kInfinite;
      }
      double largest = 0.0;
      for (std::size_t i = 0; i < curr.elements.size(); ++i) {
        largest = std::max(largest, abs_delta(prev.elements[i], curr.elements[i]));
      }
      return largest;
    }
    case ValueKind::Ref:
    case ValueKind::Lambda:
      return kInfinite;
  }
  return kInfinite;
}

// Kahn's topological order over `successors`, breaking ties by the lowest
// `position`; `pending` holds each node's unmet predecessor count and is
// consumed. Nodes flagged in `skipped` are left out.
std::vector<std::size_t> order_by_position(const std::vector<std::vector<std::size_t>>& successors,
                                           std::vector<std::size_t>& pending, const std::vector<std::size_t>& position,
                                           const std::vector<bool>& skipped) {
  const auto later = [&](std::size_t a, std::size_t b) { return position[a] > position[b]; };
  std::priority_queue<std::size_t, std::vector<std::size_t>, decltype(later)> ready(later);
  std::size_t kept = 0U;
  for (std::size_t node = 0; node < successors.size(); ++node) {
    if (skipped[node]) {
      continue;
    }
    ++kept;
    if (pending[node] == 0U) {
      ready.push(node);
    }
  }
  std::vector<std::size_t> order;
  order.reserve(kept);
  while (!ready.empty()) {
    const std::size_t node = ready.top();
    ready.pop();
    order.push_back(node);
    for (const std::size_t next : successors[node]) {
      if (--pending[next] == 0U) {
        ready.push(next);
      }
    }
  }
  return order;
}

}  // namespace

IterativeOutcome run_iterative_solve_impl(const std::vector<CellNodeId>& scc, const IterativeOptions& opts,
                                          const std::function<Value(CellNodeId)>& held,
                                          const std::function<Value(CellNodeId)>& evaluate_one,
                                          const std::function<void(CellNodeId, Value)>& commit,
                                          IterativeProgressCb progress, void* progress_user_data) {
  IterativeOutcome out;
  if (scc.empty()) {
    // Defensive: an empty component is degenerate. Treat as immediate
    // convergence so callers do not see a spurious failure flag, but
    // leave `iterations_run = 0` to make the no-op visible.
    out.converged = true;
    return out;
  }

  // The count runs verbatim; 0 runs no sweep, leaving every member untouched.
  const std::uint32_t max_iters = opts.max_iterations;
  if (max_iters == 0U) {
    return out;
  }

  // Per-cell snapshots of the previous and current sweeps; the first baseline
  // is what each member holds before the solve.
  std::vector<ConvergenceSnapshot> previous_snapshots;
  previous_snapshots.reserve(scc.size());
  std::vector<ConvergenceSnapshot> current_snapshots;
  current_snapshots.reserve(scc.size());
  for (const CellNodeId cell : scc) {
    previous_snapshots.push_back(ConvergenceSnapshot::capture(held(cell)));
  }

  for (std::uint32_t iter = 0U; iter < max_iters; ++iter) {
    current_snapshots.clear();
    double max_delta = 0.0;

    // Single Gauss-Seidel-style pass: evaluate each member in `scc` order
    // and commit its new value before evaluating the next. Excel's
    // observable behaviour is order-dependent on the natural-language
    // "iteration" anyway (it depends on traversal order), and Tarjan
    // gives us a stable order per SCC. The last-iteration commit means
    // each member sees its peers' freshest values during the same pass,
    // which is what Excel does when iterative calc is enabled.
    for (std::size_t i = 0; i < scc.size(); ++i) {
      const CellNodeId cell = scc[i];
      Value curr = evaluate_one(cell);
      // Capture the result before committing it: `commit` may reset the
      // evaluator Arena the value borrows.
      ConvergenceSnapshot curr_snapshot = ConvergenceSnapshot::capture(curr);
      const double delta = abs_delta(previous_snapshots[i], curr_snapshot);
      if (delta > max_delta) {
        max_delta = delta;
      }
      // Commit so subsequent members in this iteration (and the next
      // iteration) see the new value.
      commit(cell, curr);
      current_snapshots.push_back(std::move(curr_snapshot));
    }

    out.iterations_run = iter + 1U;

    // Optional progress callback: invoked AFTER the sweep so the caller
    // sees the residual that resulted from the work just performed and
    // BEFORE the convergence / divergence checks so the caller can
    // cancel a still-progressing solve. The callback returns `false` to
    // abort; we surface `aborted` and leave the cell store in its
    // current partially-converged state (the converged-or-not
    // accounting belongs to the caller).
    if (progress != nullptr) {
      const bool keep_going = progress(out.iterations_run, max_delta, max_iters, progress_user_data);
      if (!keep_going) {
        out.aborted = true;
        return out;
      }
    }

    // Convergence: the largest absolute change in this pass dropped
    // below the user-specified threshold. Strict-less-than mirrors the
    // Excel spec (`max_change` is a hard upper bound, not inclusive).
    if (max_delta < opts.max_change) {
      out.converged = true;
      return out;
    }

    std::swap(previous_snapshots, current_snapshots);
  }

  // Excel has no residual-growth cutoff. Iteration-limit exhaustion leaves
  // the last commits intact; `converged` stays false to signal that the
  // finite budget was consumed rather than a threshold met.
  return out;
}

void fuse_cyclic_components(ComponentList* components, const DepGraph& graph) {
  const ComponentList& comps = *components;
  std::unordered_map<CellNodeId, std::size_t, CellNodeIdHash> comp_of;
  for (std::size_t i = 0; i < comps.size(); ++i) {
    for (const CellNodeId c : comps[i]) {
      comp_of.emplace(c, i);
    }
  }
  // Every cyclic component and every component downstream of one.
  std::vector<bool> in_fused(comps.size(), false);
  std::vector<std::size_t> stack;
  for (std::size_t i = 0; i < comps.size(); ++i) {
    if (is_cyclic_component(comps[i], graph)) {
      in_fused[i] = true;
      stack.push_back(i);
    }
  }
  while (!stack.empty()) {
    const std::size_t cur = stack.back();
    stack.pop_back();
    for (const CellNodeId c : comps[cur]) {
      for (const CellNodeId dependent : graph.dependents(c)) {
        const auto it = comp_of.find(dependent);
        if (it != comp_of.end() && !in_fused[it->second]) {
          in_fused[it->second] = true;
          stack.push_back(it->second);
        }
      }
    }
  }
  std::unordered_set<std::size_t> fused;
  for (std::size_t i = 0; i < comps.size(); ++i) {
    if (in_fused[i]) {
      fused.insert(i);
    }
  }
  if (fused.size() < 2U) {
    return;
  }

  ComponentList merged;
  merged.reserve(comps.size(), comps.member_count());
  std::vector<CellNodeId> fused_cells;
  std::size_t fused_position = comps.size();
  // `comps` is in dependency order and the fused set holds every dependent of its members, so taking its
  // components in that order keeps precedents first; cells of one component go by address.
  for (std::size_t i = 0; i < comps.size(); ++i) {
    if (fused.count(i) != 0U) {
      fused_position = std::min(fused_position, i);
      std::vector<CellNodeId> cells(comps[i].begin(), comps[i].end());
      sort_cell_ids(cells);
      fused_cells.insert(fused_cells.end(), cells.begin(), cells.end());
    }
  }
  for (std::size_t i = 0; i < comps.size(); ++i) {
    if (fused.count(i) != 0U) {
      if (i == fused_position) {
        merged.push_back(fused_cells);
      }
      continue;
    }
    merged.push_back(comps[i]);
  }
  std::unordered_map<CellNodeId, std::size_t, CellNodeIdHash> new_comp_of;
  for (std::size_t i = 0; i < merged.size(); ++i) {
    for (const CellNodeId c : merged[i]) {
      new_comp_of.emplace(c, i);
    }
  }
  std::vector<std::vector<std::size_t>> successors(merged.size());
  std::vector<std::size_t> pending(merged.size(), 0U);
  for (std::size_t i = 0; i < merged.size(); ++i) {
    for (const CellNodeId c : merged[i]) {
      for (const DepGraph::OutEdge& edge : graph.dependencies(c)) {
        const CellNodeId dep = edge.node;
        const auto it = new_comp_of.find(dep);
        if (it != new_comp_of.end() && it->second != i) {
          successors[it->second].push_back(i);
          ++pending[i];
        }
      }
    }
  }
  ComponentList ordered;
  ordered.reserve(merged.size(), merged.member_count());
  // Layer by layer, as the parallel scheduler walks the graph, each in the original order.
  std::vector<std::size_t> layer;
  for (std::size_t i = 0; i < merged.size(); ++i) {
    if (pending[i] == 0U) {
      layer.push_back(i);
    }
  }
  std::vector<std::size_t> next_layer;
  while (!layer.empty()) {
    sort_by_index(layer, std::less<std::size_t>{});
    next_layer.clear();
    for (const std::size_t i : layer) {
      ordered.push_back(merged[i]);
      for (const std::size_t reader : successors[i]) {
        if (--pending[reader] == 0U) {
          next_layer.push_back(reader);
        }
      }
    }
    layer.swap(next_layer);
  }
  *components = std::move(ordered);
}

std::vector<std::size_t> read_cycle_members(const std::vector<std::vector<std::size_t>>& reads) {
  const std::size_t count = reads.size();
  const std::size_t kUnvisited = std::numeric_limits<std::size_t>::max();
  std::vector<std::size_t> indices(count, kUnvisited);
  std::vector<std::size_t> low_links(count, kUnvisited);
  std::vector<std::size_t> component_stack;
  std::vector<bool> on_component_stack(count, false);
  std::vector<bool> is_member(count, false);
  std::size_t next_index = 0U;

  struct Frame {
    std::size_t node;
    std::size_t next_edge;
  };
  std::vector<Frame> dfs_stack;

  for (std::size_t root = 0; root < count; ++root) {
    if (indices[root] != kUnvisited) {
      continue;
    }
    indices[root] = next_index;
    low_links[root] = next_index;
    ++next_index;
    component_stack.push_back(root);
    on_component_stack[root] = true;
    dfs_stack.push_back({root, 0U});

    while (!dfs_stack.empty()) {
      Frame& frame = dfs_stack.back();
      const std::size_t node = frame.node;
      if (frame.next_edge < reads[node].size()) {
        const std::size_t next = reads[node][frame.next_edge++];
        if (next >= count) {
          continue;
        }
        if (indices[next] == kUnvisited) {
          indices[next] = next_index;
          low_links[next] = next_index;
          ++next_index;
          component_stack.push_back(next);
          on_component_stack[next] = true;
          dfs_stack.push_back({next, 0U});
          continue;
        }
        if (on_component_stack[next]) {
          low_links[node] = std::min(low_links[node], indices[next]);
        }
        continue;
      }

      dfs_stack.pop_back();
      if (!dfs_stack.empty()) {
        const std::size_t parent = dfs_stack.back().node;
        low_links[parent] = std::min(low_links[parent], low_links[node]);
      }
      if (low_links[node] != indices[node]) {
        continue;
      }

      std::vector<std::size_t> component;
      while (!component_stack.empty()) {
        const std::size_t member = component_stack.back();
        component_stack.pop_back();
        on_component_stack[member] = false;
        component.push_back(member);
        if (member == node) {
          break;
        }
      }
      if (component.size() > 1U) {
        for (const std::size_t member : component) {
          is_member[member] = true;
        }
      } else {
        const std::size_t only = component.front();
        if (std::find(reads[only].begin(), reads[only].end(), only) != reads[only].end()) {
          is_member[only] = true;
        }
      }
    }
  }

  std::vector<std::size_t> members;
  for (std::size_t node = 0; node < count; ++node) {
    if (is_member[node]) {
      members.push_back(node);
    }
  }
  return members;
}

std::vector<std::size_t> order_non_members(const SettleOutcome& outcome) {
  const std::size_t count = outcome.last_reads.size();
  std::vector<bool> is_member(count, false);
  for (const std::size_t member : outcome.members) {
    if (member < count) {
      is_member[member] = true;
    }
  }

  std::vector<std::size_t> position(count, count);
  for (std::size_t i = 0; i < outcome.last_order.size(); ++i) {
    const std::size_t node = outcome.last_order[i];
    if (node < count) {
      position[node] = i;
    }
  }
  for (std::size_t node = 0; node < count; ++node) {
    if (position[node] == count) {
      position[node] = outcome.last_order.size() + node;
    }
  }

  std::vector<std::size_t> pending(count, 0U);
  std::vector<std::vector<std::size_t>> readers(count);
  for (std::size_t node = 0; node < count; ++node) {
    if (is_member[node]) {
      continue;
    }
    for (const std::size_t read : outcome.last_reads[node]) {
      if (read >= count || is_member[read]) {
        continue;
      }
      ++pending[node];
      readers[read].push_back(node);
    }
  }

  return order_by_position(readers, pending, position, is_member);
}

SettleOutcome settle_cycle_by_reads(
    std::size_t count,
    const std::function<Value(std::size_t, std::vector<std::size_t>*, std::vector<ObservedReadRegion>*)>& evaluate_one,
    const std::function<void(std::size_t, Value)>& commit) {
  // Branch-dependent reads can change after a reordering. A component that
  // still changes its read order at the pass limit remains unresolved.
  constexpr int kMaxPasses = 4;
  std::vector<std::size_t> order(count);
  std::iota(order.begin(), order.end(), std::size_t{0});
  std::vector<std::vector<std::size_t>> reads(count);
  std::vector<std::vector<ObservedReadRegion>> regions(count);
  std::vector<std::size_t> position(count);
  const auto finish = [&](bool settled, std::vector<std::size_t> members) {
    SettleOutcome outcome;
    outcome.settled = settled;
    outcome.members = std::move(members);
    outcome.last_order = std::move(order);
    outcome.last_reads = std::move(reads);
    if (settled) {
      outcome.trace.local_reads = outcome.last_reads;
      outcome.trace.regions = std::move(regions);
    }
    return outcome;
  };
  for (int pass = 0; pass < kMaxPasses; ++pass) {
    for (std::size_t i = 0; i < count; ++i) {
      position[order[i]] = i;
    }
    bool read_ahead = false;
    bool read_self = false;
    for (std::size_t i = 0; i < count; ++i) {
      const std::size_t member = order[i];
      reads[member].clear();
      regions[member].clear();
      commit(member, evaluate_one(member, &reads[member], &regions[member]));
      for (const std::size_t read : reads[member]) {
        if (read == member) {
          read_self = true;
          continue;
        }
        if (read >= count) {
          continue;
        }
        read_ahead = read_ahead || position[read] > i;
      }
    }
    if (!read_self && !read_ahead) {
      return finish(true, {});
    }
    if (read_self) {
      return finish(false, read_cycle_members(reads));
    }
    // Kahn over the observed reads, keeping the previous order among ties;
    // a member left over sits on a cycle of reads.
    std::vector<std::size_t> pending(count, 0U);
    std::vector<std::vector<std::size_t>> readers(count);
    for (std::size_t member = 0; member < count; ++member) {
      for (const std::size_t read : reads[member]) {
        if (read >= count) {
          continue;
        }
        ++pending[member];
        readers[read].push_back(member);
      }
    }
    std::vector<std::size_t> next;
    next.reserve(count);
    // Rounds over `order`: a member freed behind the scan waits for the next round.
    using Slot = std::pair<std::size_t, std::size_t>;
    std::priority_queue<Slot, std::vector<Slot>, std::greater<Slot>> ready;
    for (std::size_t i = 0; i < count; ++i) {
      if (pending[order[i]] == 0U) {
        ready.emplace(0U, i);
      }
    }
    while (!ready.empty()) {
      const auto [round, at] = ready.top();
      ready.pop();
      next.push_back(order[at]);
      for (const std::size_t reader : readers[order[at]]) {
        if (--pending[reader] == 0U) {
          ready.emplace(position[reader] > at ? round : round + 1U, position[reader]);
        }
      }
    }
    if (next.size() < count) {
      return finish(false, read_cycle_members(reads));
    }
    if (pass + 1 < kMaxPasses) {
      order.swap(next);
    }
  }
  std::vector<std::size_t> members(count);
  std::iota(members.begin(), members.end(), std::size_t{0});
  return finish(false, std::move(members));
}

}  // namespace formulon::eval
