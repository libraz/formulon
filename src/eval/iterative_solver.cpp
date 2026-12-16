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
#include <string_view>
#include <unordered_map>
#include <unordered_set>
#include <utility>
#include <vector>

#include "eval/dep_graph.h"
#include "utils/arena.h"
#include "utils/resource_budget.h"
#include "value.h"

namespace formulon::eval {
namespace {

// A Value may borrow the evaluator's per-pass Arena. Keeping a borrowed Value
// as the previous-iteration baseline is therefore unsafe: the next member of
// an SCC can reset the arena and free that payload before the baseline is
// compared. ConvergenceSnapshot owns the only payloads that participate in
// convergence (scalar values and Text bytes) and intentionally treats all
// pointer-shaped kinds as unstable without retaining or dereferencing them.
// Text bytes are copied into a solver-owned, capped Arena; the view is valid
// only while the snapshot's corresponding Arena remains the previous/current
// sweep buffer.
struct ConvergenceSnapshot {
  ValueKind kind = ValueKind::Blank;
  // Scalar kinds are copied by value. This member is never populated for
  // Text, Array, Lambda, or Ref, so it cannot retain a borrowed pointer.
  Value scalar = Value::blank();
  // Text is copied with an explicit byte length so embedded NUL bytes remain
  // part of the convergence baseline. An allocation failure makes the
  // snapshot incomparable rather than allowing a false convergence result.
  std::string_view text;
  bool comparable = true;

  static ConvergenceSnapshot capture(const Value& value, Arena& arena) noexcept {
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
      case ValueKind::Text: {
        const std::string_view bytes = value.as_text();
        if (bytes.empty()) {
          break;
        }
        snapshot.text = arena.intern(bytes);
        if (snapshot.text.size() != bytes.size()) {
          snapshot.comparable = false;
        }
        break;
      }
      case ValueKind::Array:
      case ValueKind::Ref:
      case ValueKind::Lambda:
        // Never call an accessor for pointer-shaped payloads. Their shape,
        // contents, and pointer identity are all arena-lifetime dependent;
        // any such result must keep the residual at +infinity.
        snapshot.comparable = false;
        break;
    }
    return snapshot;
  }
};

// Returns the absolute delta between `prev` and `curr` for the purpose of
// the convergence test.
//
// Numeric -> Numeric is the only "small delta" case: we return
// `|curr.as_number() - prev.as_number()|`, treating NaN as +infinity so a
// formula that converged onto NaN never claims convergence (Excel surfaces
// NaN as `#NUM!` in practice, but we play it safe at the solver layer).
//
// Any kind change, an incomparable snapshot, or any non-numeric pair returns
// +infinity. Same-kind Text, Bool, Error, and Blank values compare their
// copied payloads. Array, Lambda, and Ref snapshots always return +infinity:
// no arena-backed payload is retained or dereferenced by the convergence
// checker.
double abs_delta(const ConvergenceSnapshot& prev, const ConvergenceSnapshot& curr) noexcept {
  if (!prev.comparable || !curr.comparable || prev.kind != curr.kind) {
    return std::numeric_limits<double>::infinity();
  }
  switch (curr.kind) {
    case ValueKind::Blank:
    case ValueKind::Bool:
    case ValueKind::Error:
    case ValueKind::Picture:
      return (prev.scalar == curr.scalar) ? 0.0 : std::numeric_limits<double>::infinity();
    case ValueKind::Number: {
      const double prev_num = prev.scalar.as_number();
      const double curr_num = curr.scalar.as_number();
      if (std::isnan(prev_num) || std::isnan(curr_num)) {
        return std::numeric_limits<double>::infinity();
      }
      return std::fabs(curr_num - prev_num);
    }
    case ValueKind::Text:
      return (prev.text == curr.text) ? 0.0 : std::numeric_limits<double>::infinity();
    case ValueKind::Array:
    case ValueKind::Ref:
    case ValueKind::Lambda:
      return std::numeric_limits<double>::infinity();
  }
  return std::numeric_limits<double>::infinity();
}

// Kahn's topological order over `successors`, breaking ties by the lowest
// `position`; `pending` holds each node's unmet predecessor count and is
// consumed. Nodes flagged in `skipped` (when given) are left out.
std::vector<std::size_t> order_by_position(const std::vector<std::vector<std::size_t>>& successors,
                                           std::vector<std::size_t>& pending, const std::vector<std::size_t>& position,
                                           const std::vector<bool>* skipped) {
  const auto later = [&](std::size_t a, std::size_t b) { return position[a] > position[b]; };
  std::priority_queue<std::size_t, std::vector<std::size_t>, decltype(later)> ready(later);
  std::size_t kept = 0U;
  for (std::size_t node = 0; node < successors.size(); ++node) {
    if (skipped != nullptr && (*skipped)[node]) {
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

  // Clamp into `[1, kMaxIterationsCap]`. The lower bound makes the loop
  // body run once before the convergence check inspects a delta. The upper
  // bound is Excel's own dialog limit, repeated here so a caller that built
  // `IterativeOptions` by hand cannot ask for a sweep count this solver has
  // no way to abandon: there is no wall-clock limit anywhere in the engine
  // and `progress` is null unless the host opted in.
  std::uint32_t max_iters = (opts.max_iterations == 0U) ? 1U : opts.max_iterations;
  if (max_iters > kMaxIterationsCap) {
    max_iters = kMaxIterationsCap;
  }

  // Per-cell snapshots of the previous and current iterations. Seed the
  // previous vector with comparable Blank values to preserve the legacy solver
  // contract: a Blank result can converge on the first sweep, while Number
  // and Text results still see the initial kind mismatch as +infinity. Text
  // views point into the matching Arena only:
  // `previous_snapshots` is never reset while it is the baseline, and the
  // two vector/Arena pairs are swapped only after the current sweep finishes.
  // Stable SCC order provides a direct ordinal lookup without per-cell hash
  // nodes, while the two buffers bound retained Text storage to two sweeps.
  std::vector<ConvergenceSnapshot> previous_snapshots(scc.size());
  std::vector<ConvergenceSnapshot> current_snapshots;
  current_snapshots.reserve(scc.size());
  Arena previous_arena(kDefaultArenaChunkBytes, kMaxEvalArenaBytes);
  Arena current_arena(kDefaultArenaChunkBytes, kMaxEvalArenaBytes);

  for (std::uint32_t iter = 0U; iter < max_iters; ++iter) {
    // At this point current_arena/current_snapshots belong to the sweep that
    // is no longer the convergence baseline. Drop its views before resetting
    // the Arena; previous_arena/previous_snapshots still hold the complete
    // prior sweep.
    current_snapshots.clear();
    current_arena.reset();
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
      // Capture the result before committing it. `commit` may copy the value
      // into workbook storage or otherwise advance/reset the evaluator
      // Arena; the convergence check must only inspect the current sweep's
      // owned snapshot.
      ConvergenceSnapshot curr_snapshot = ConvergenceSnapshot::capture(curr, current_arena);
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

    // The current vector's views now become the next iteration's baseline.
    // The old baseline is moved to the current buffer and will be cleared only
    // at the top of the next sweep, before its Arena is reset.
    std::swap(previous_snapshots, current_snapshots);
    std::swap(previous_arena, current_arena);
  }

  // Excel has no residual-growth cutoff. Iteration-limit exhaustion leaves
  // the last commits intact; `converged` stays false to signal that the
  // finite budget was consumed rather than a threshold met.
  return out;
}

void fuse_cyclic_components(std::vector<std::vector<CellNodeId>>* components, const DepGraph& graph) {
  std::vector<std::vector<CellNodeId>>& comps = *components;
  std::vector<std::size_t> cyclic;
  for (std::size_t i = 0; i < comps.size(); ++i) {
    if (is_cyclic_component(comps[i], graph)) {
      cyclic.push_back(i);
    }
  }
  if (cyclic.size() < 2U) {
    return;
  }
  std::unordered_map<CellNodeId, std::size_t, CellNodeIdHash> comp_of;
  for (std::size_t i = 0; i < comps.size(); ++i) {
    for (const CellNodeId c : comps[i]) {
      comp_of.emplace(c, i);
    }
  }
  const auto precedents_of = [&](std::size_t comp) {
    std::unordered_set<std::size_t> seen;
    std::vector<std::size_t> stack{comp};
    while (!stack.empty()) {
      const std::size_t cur = stack.back();
      stack.pop_back();
      for (const CellNodeId c : comps[cur]) {
        for (const CellNodeId dep : graph.dependencies_of_ref(c)) {
          const auto it = comp_of.find(dep);
          if (it != comp_of.end() && it->second != comp && seen.insert(it->second).second) {
            stack.push_back(it->second);
          }
        }
      }
    }
    return seen;
  };
  std::unordered_set<std::size_t> fused;
  std::unordered_set<std::size_t> downstream;
  const auto absorb = [&](std::size_t comp) {
    fused.insert(comp);
    downstream.erase(comp);
    std::vector<std::size_t> stack{comp};
    while (!stack.empty()) {
      const std::size_t cur = stack.back();
      stack.pop_back();
      for (const CellNodeId c : comps[cur]) {
        for (const CellNodeId dependent : graph.dependents_of_ref(c)) {
          const auto it = comp_of.find(dependent);
          if (it != comp_of.end() && fused.count(it->second) == 0U && downstream.insert(it->second).second) {
            stack.push_back(it->second);
          }
        }
      }
    }
  };
  for (const std::size_t k : cyclic) {
    if (fused.empty()) {
      absorb(k);
      continue;
    }
    bool eligible = true;
    for (const std::size_t p : precedents_of(k)) {
      if (fused.count(p) == 0U && downstream.count(p) != 0U) {
        eligible = false;
        break;
      }
    }
    if (eligible) {
      absorb(k);
    }
  }
  if (fused.size() < 2U) {
    return;
  }

  // Rebuild in dependency order (Kahn, ties by original position).
  std::vector<std::vector<CellNodeId>> merged;
  std::vector<std::size_t> position;
  std::vector<CellNodeId> fused_cells;
  std::size_t fused_position = comps.size();
  for (std::size_t i = 0; i < comps.size(); ++i) {
    if (fused.count(i) != 0U) {
      fused_position = std::min(fused_position, i);
      fused_cells.insert(fused_cells.end(), comps[i].begin(), comps[i].end());
    }
  }
  sort_cell_ids(fused_cells);
  for (std::size_t i = 0; i < comps.size(); ++i) {
    if (fused.count(i) != 0U) {
      if (i == fused_position) {
        merged.push_back(std::move(fused_cells));
        position.push_back(i);
      }
      continue;
    }
    merged.push_back(std::move(comps[i]));
    position.push_back(i);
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
      for (const CellNodeId dep : graph.dependencies_of_ref(c)) {
        const auto it = new_comp_of.find(dep);
        if (it != new_comp_of.end() && it->second != i) {
          successors[it->second].push_back(i);
          ++pending[i];
        }
      }
    }
  }
  std::vector<std::vector<CellNodeId>> ordered;
  ordered.reserve(merged.size());
  for (const std::size_t i : order_by_position(successors, pending, position, nullptr)) {
    ordered.push_back(std::move(merged[i]));
  }
  comps = std::move(ordered);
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

  return order_by_position(readers, pending, position, &is_member);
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
    std::vector<bool> placed(count, false);
    while (next.size() < count) {
      bool progressed = false;
      for (const std::size_t member : order) {
        if (placed[member] || pending[member] != 0U) {
          continue;
        }
        placed[member] = true;
        next.push_back(member);
        for (const std::size_t reader : readers[member]) {
          --pending[reader];
        }
        progressed = true;
      }
      if (!progressed) {
        return finish(false, read_cycle_members(reads));
      }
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
