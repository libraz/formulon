//
// Cycle-closure detection of `RecalcEngine`: whether a write or a newly
// registered formula closes a dependency cycle, searched from the candidate
// cells noted at registration, and the visit counter that bounds the search.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <unordered_set>
#include <vector>

#include "eval/dep_extractor.h"
#include "eval/dep_graph.h"
#include "eval/recalc_engine.h"
#include "sheet.h"
#include "workbook.h"

namespace formulon::eval {

bool RecalcEngine::has_cycle_state() const {
  std::lock_guard<std::mutex> guard(mutex_);
  return !unresolved_cycle_cells_.empty() || !cycle_readers_.empty();
}

bool RecalcEngine::write_closes_cycle(const Workbook& workbook, std::uint32_t sheet_id, std::uint32_t first_row,
                                      std::uint32_t first_col, std::uint32_t last_row, std::uint32_t last_col,
                                      const ExtractedDeps& deps) const {
  if (sheet_id >= kRangeNodeSheetId || sheet_id >= workbook.sheet_count() || first_row > last_row ||
      first_col > last_col) {
    return false;
  }
  std::lock_guard<std::mutex> guard(mutex_);
  const auto contains = [sheet_id, first_row, first_col, last_row, last_col](CellNodeId cell) {
    return cell.sheet_id == sheet_id && cell.row >= first_row && cell.row <= last_row && cell.col >= first_col &&
           cell.col <= last_col;
  };
  const auto intersects = [sheet_id, first_row, first_col, last_row, last_col](const CellRangeDependency& range) {
    return range.sheet_id == sheet_id && range.row_first <= last_row && range.row_last >= first_row &&
           range.col_first <= last_col && range.col_last >= first_col;
  };
  if (std::any_of(deps.cell_deps.begin(), deps.cell_deps.end(), contains) ||
      std::any_of(deps.range_deps.begin(), deps.range_deps.end(), intersects)) {
    return true;
  }

  std::vector<CellNodeId> dependencies = deps.cell_deps;
  for (const CellNodeId dependency : deps.cell_deps) {
    if (dependency.sheet_id >= workbook.sheet_count()) {
      continue;
    }
    const Sheet& sheet = workbook.sheet(dependency.sheet_id);
    const std::optional<SpillFootprint> footprint =
        sheet.committed_spill_footprint_covering(dependency.row, dependency.col);
    if (footprint.has_value()) {
      dependencies.push_back(CellNodeId{dependency.sheet_id, footprint->anchor_row, footprint->anchor_col});
    }
  }
  // An interned rectangle enters through its range node, whose edges reach its formula cells one step at a time.
  std::vector<bool> interned(deps.range_deps.size(), false);
  if (!deps.range_deps.empty()) {
    range_dependencies_.for_each_distinct_range(
        [&](std::uint32_t range_id, const CellRangeDependency& range, const std::vector<CellNodeId>& owners) {
          (void)owners;
          for (std::size_t i = 0; i < deps.range_deps.size(); ++i) {
            if (!interned[i] && deps.range_deps[i] == range) {
              interned[i] = true;
              dependencies.push_back(range_node(range_id));
            }
          }
        });
  }
  for (std::size_t i = 0; i < deps.range_deps.size(); ++i) {
    const CellRangeDependency& range = deps.range_deps[i];
    if (range.sheet_id >= workbook.sheet_count()) {
      continue;
    }
    const Sheet& sheet = workbook.sheet(range.sheet_id);
    if (!interned[i]) {
      for (const CellAddress cell :
           sheet.formula_cells_in(range.row_first, range.col_first, range.row_last, range.col_last)) {
        dependencies.push_back(CellNodeId{range.sheet_id, cell.row, cell.col});
      }
    }
    for (const SpillFootprint& footprint : sheet.committed_spill_footprints()) {
      if (footprint.rows == 0U || footprint.cols == 0U) {
        continue;
      }
      const std::uint32_t spill_last_row = footprint.anchor_row + footprint.rows - 1U;
      const std::uint32_t spill_last_col = footprint.anchor_col + footprint.cols - 1U;
      if (footprint.anchor_row <= range.row_last && spill_last_row >= range.row_first &&
          footprint.anchor_col <= range.col_last && spill_last_col >= range.col_first) {
        dependencies.push_back(CellNodeId{range.sheet_id, footprint.anchor_row, footprint.anchor_col});
      }
    }
  }
  sort_unique_cell_ids(dependencies);
  // A formula reading its own committed spill closes a cycle whether or not the target has readers.
  if (std::any_of(dependencies.begin(), dependencies.end(), contains)) {
    return true;
  }

  const auto target_sheet = static_cast<std::uint16_t>(sheet_id);
  std::vector<CellNodeId> targets;
  targets.push_back(CellNodeId{target_sheet, first_row, first_col});
  if (first_row == last_row && first_col == last_col) {
    range_dependencies_.for_each_range_covering(
        CellNodeId{target_sheet, first_row, first_col},
        [&targets](std::uint32_t range_id) { targets.push_back(range_node(range_id)); });
  } else {
    for (const CellAddress cell : workbook.sheet(sheet_id).formula_cells_in(first_row, first_col, last_row, last_col)) {
      targets.push_back(CellNodeId{target_sheet, cell.row, cell.col});
    }
    referenced_cells_.for_each_in(target_sheet, first_row, first_col, last_row, last_col,
                                  [&targets, target_sheet](std::uint32_t row, std::uint32_t col) {
                                    targets.push_back(CellNodeId{target_sheet, row, col});
                                  });
    range_dependencies_.for_each_distinct_range([&targets, &intersects](std::uint32_t range_id,
                                                                        const CellRangeDependency& range,
                                                                        const std::vector<CellNodeId>& owners) {
      (void)owners;
      if (intersects(range)) {
        targets.push_back(range_node(range_id));
      }
    });
  }
  sort_unique_cell_ids(targets);
  if (std::none_of(targets.begin(), targets.end(),
                   [this](CellNodeId target) { return !graph_.dependents(target).empty(); })) {
    return false;
  }
  return closure_search_locked(targets, dependencies);
}

bool RecalcEngine::resolve_closure_candidates(const Workbook& /*workbook*/) {
  std::lock_guard<std::mutex> guard(mutex_);
  return resolve_closure_candidates_locked();
}

void RecalcEngine::discard_closure_candidates() {
  std::lock_guard<std::mutex> guard(mutex_);
  closure_candidates_.clear();
  closure_overflow_ = false;
}

std::uint64_t RecalcEngine::closure_visits() const {
  std::lock_guard<std::mutex> guard(mutex_);
  return closure_visits_;
}

bool RecalcEngine::resolve_closure_candidates_locked() {
  if (!unresolved_cycle_cells_.empty() || !cycle_readers_.empty()) {
    closure_candidates_.clear();
    closure_overflow_ = false;
    return false;
  }
  const bool overflow = closure_overflow_;
  std::vector<CellNodeId> candidates;
  if (!overflow) {
    candidates.assign(closure_candidates_.begin(), closure_candidates_.end());
    sort_cell_ids(candidates);
  }
  closure_candidates_.clear();
  closure_overflow_ = false;
  if (overflow) {
    return has_graph_cycle_locked(/*count_visits=*/true);
  }
  // A candidate whose search finds no cycle lies on none, so later searches skip it.
  std::unordered_set<CellNodeId, CellNodeIdHash> cleared;
  for (const CellNodeId candidate : candidates) {
    if (candidate_closes_cycle_locked(candidate, cleared)) {
      return true;
    }
    cleared.insert(candidate);
  }
  return false;
}

bool RecalcEngine::has_graph_cycle_locked(bool count_visits) const {
  std::uint64_t visited = 0U;
  const bool cyclic = graph_.has_cycle(&visited);
  if (count_visits) {
    closure_visits_ += visited;
  }
  return cyclic;
}

bool RecalcEngine::candidate_closes_cycle_locked(CellNodeId candidate,
                                                 const std::unordered_set<CellNodeId, CellNodeIdHash>& cleared) const {
  std::vector<CellNodeId> dependencies = graph_.dependencies_of(candidate);
  dependencies.erase(std::remove_if(dependencies.begin(), dependencies.end(),
                                    [&cleared](CellNodeId cell) { return cleared.count(cell) != 0U; }),
                     dependencies.end());
  return closure_search_locked(std::vector<CellNodeId>{candidate}, dependencies, &cleared);
}

bool RecalcEngine::closure_search_locked(const std::vector<CellNodeId>& targets,
                                         const std::vector<CellNodeId>& dependencies,
                                         const std::unordered_set<CellNodeId, CellNodeIdHash>* cleared) const {
  const auto walkable = [cleared](CellNodeId cell) { return cleared == nullptr || cleared->count(cell) == 0U; };
  std::unordered_set<CellNodeId, CellNodeIdHash> target_seen(targets.begin(), targets.end());
  std::unordered_set<CellNodeId, CellNodeIdHash> dependency_seen(dependencies.begin(), dependencies.end());
  if (std::any_of(target_seen.begin(), target_seen.end(),
                  [&dependency_seen](CellNodeId cell) { return dependency_seen.count(cell) != 0U; })) {
    closure_visits_ += static_cast<std::uint64_t>(target_seen.size() + dependency_seen.size());
    return true;
  }
  closure_visits_ += static_cast<std::uint64_t>(target_seen.size() + dependency_seen.size());
  std::vector<CellNodeId> target_queue(target_seen.begin(), target_seen.end());
  std::vector<CellNodeId> dependency_queue(dependency_seen.begin(), dependency_seen.end());
  sort_cell_ids(target_queue);
  sort_cell_ids(dependency_queue);
  std::size_t target_head = 0U;
  std::size_t dependency_head = 0U;
  // Each direction holds its head's list until the head advances, so a range node's members are read once.
  constexpr std::size_t kNotRead = static_cast<std::size_t>(-1);
  DependentList dependents;
  std::size_t dependents_head = kNotRead;
  std::size_t target_neighbor = 0U;
  DependencyList precedents;
  DependencyList::iterator precedent_cursor;
  std::size_t precedents_head = kNotRead;
  const auto next_target_neighbor = [&]() -> std::optional<CellNodeId> {
    while (target_head < target_queue.size()) {
      if (dependents_head != target_head) {
        dependents = graph_.dependents(target_queue[target_head]);
        dependents_head = target_head;
      }
      if (target_neighbor == dependents.size()) {
        ++target_head;
        target_neighbor = 0U;
        continue;
      }
      const CellNodeId dependent = dependents[target_neighbor++];
      if (walkable(dependent) && target_seen.insert(dependent).second) {
        return dependent;
      }
    }
    return std::nullopt;
  };
  const auto next_dependency_neighbor = [&]() -> std::optional<CellNodeId> {
    while (dependency_head < dependency_queue.size()) {
      if (precedents_head != dependency_head) {
        precedents = graph_.dependencies(dependency_queue[dependency_head]);
        precedent_cursor = precedents.begin();
        precedents_head = dependency_head;
      }
      if (precedent_cursor == precedents.end()) {
        ++dependency_head;
        continue;
      }
      const CellNodeId precedent = (*precedent_cursor).node;
      ++precedent_cursor;
      if (walkable(precedent) && dependency_seen.insert(precedent).second) {
        return precedent;
      }
    }
    return std::nullopt;
  };
  while (target_head < target_queue.size() && dependency_head < dependency_queue.size()) {
    const std::optional<CellNodeId> dependent = next_target_neighbor();
    if (!dependent.has_value()) {
      return false;
    }
    ++closure_visits_;
    if (dependency_seen.count(*dependent) != 0U) {
      return true;
    }
    target_queue.push_back(*dependent);

    const std::optional<CellNodeId> precedent = next_dependency_neighbor();
    if (!precedent.has_value()) {
      return false;
    }
    ++closure_visits_;
    if (target_seen.count(*precedent) != 0U) {
      return true;
    }
    dependency_queue.push_back(*precedent);
  }
  return false;
}

void RecalcEngine::note_closure_candidate_locked(CellNodeId cell) {
  if (closure_overflow_) {
    return;
  }
  closure_candidates_.insert(cell);
  if (closure_candidates_.size() > kMaxClosureCandidates) {
    closure_candidates_.clear();
    closure_overflow_ = true;
  }
}

}  // namespace formulon::eval
