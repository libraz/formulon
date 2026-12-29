//
// Structural-edit re-key: applies a row/column edit's cell rule to the engine's cell-keyed state in place, so a
// formula whose dependencies move with it keeps its registration instead of being extracted again.
//
// The caller unregisters the formulas the edit removes and names the formulas that must register again (their
// dependency shape changed). Everything else moves by `shift_cell`: graph nodes and edges, range owners, the
// cell-keyed sets. A range rectangle on the edited sheet either stays outside the moving region, translates
// with it, or keeps its extent while cells move inside it (a whole-axis rectangle, or one crossing a band
// edit's band); the last kind has its formula-cell edges rebuilt once the sheet has moved.

#include <cassert>
#include <cstdint>
#include <mutex>
#include <string>
#include <unordered_set>
#include <utility>
#include <vector>

#include "eval/dep_graph.h"
#include "eval/recalc_engine.h"
#include "sheet.h"
#include "sheet_metadata.h"
#include "utils/a1_ref.h"
#include "utils/index_sort.h"
#include "workbook.h"

namespace formulon::eval {
namespace {

bool apply_structural_edit(const void* context, std::uint32_t& row, std::uint32_t& col) noexcept {
  return shift_cell(*static_cast<const StructuralEdit*>(context), row, col);
}

enum class RangeFate : std::uint8_t { kUntouched, kTranslated, kKept, kReshaped };

// How a rectangle on the edited sheet meets the edit. A rectangle the edit reshapes (a straddling insert, a clamp,
// a band-delete shrink, a far end pushed off the grid) leaves `moved` unset.
RangeFate classify_range(const CellRangeDependency& range, const StructuralEdit& edit, CellRangeDependency* moved) {
  MergeRange shifted;
  switch (rect_fate(edit, MergeRange{range.row_first, range.col_first, range.row_last, range.col_last}, &shifted)) {
    case RectFate::kUntouched:
      return RangeFate::kUntouched;
    case RectFate::kKept:
      return RangeFate::kKept;
    case RectFate::kTranslated:
      break;
    case RectFate::kReshaped:
      return RangeFate::kReshaped;
  }
  *moved = range;
  moved->row_first = shifted.first_row;
  moved->col_first = shifted.first_col;
  moved->row_last = shifted.last_row;
  moved->col_last = shifted.last_col;
  return RangeFate::kTranslated;
}

std::string cell_text(CellNodeId cell) {
  return std::to_string(cell.sheet_id) + ':' + std::to_string(cell.row) + ':' + std::to_string(cell.col);
}

std::string range_text(const CellRangeDependency& range) {
  return std::to_string(range.sheet_id) + ':' + std::to_string(range.row_first) + ':' +
         std::to_string(range.col_first) + ':' + std::to_string(range.row_last) + ':' + std::to_string(range.col_last);
}

}  // namespace

std::vector<CellNodeId> RecalcEngine::rekey_for_structural_edit(std::uint16_t sheet_id, const StructuralEdit& edit,
                                                                const std::vector<CellNodeId>& reregister,
                                                                const std::vector<CellNodeId>& rewritten) {
  std::lock_guard<std::mutex> guard(mutex_);
  return rekey_for_structural_edit_locked(sheet_id, edit, reregister, rewritten);
}

void RecalcEngine::finish_structural_edit(const Workbook& workbook) {
  std::lock_guard<std::mutex> guard(mutex_);
  finish_structural_edit_locked(workbook);
}

std::string RecalcEngine::structural_digest_for_testing() const {
  std::lock_guard<std::mutex> guard(mutex_);
  const auto node_text = [this](CellNodeId node) {
    return is_range_node(node) ? "range " + range_text(range_dependencies_.range_of(node.row)) : cell_text(node);
  };
  std::vector<std::string> lines;
  std::unordered_set<CellNodeId, CellNodeIdHash> nodes;
  graph_.collect_nodes(&nodes);
  for (const CellNodeId node : nodes) {
    for (const DepGraph::OutEdge& edge : graph_.dependencies(node)) {
      const auto has = [&edge](DepGraph::DependencySource source) {
        return (edge.sources & static_cast<std::uint8_t>(source)) != 0U;
      };
      std::string line = "edge " + node_text(node) + " -> " + node_text(edge.node);
      if (has(DepGraph::DependencySource::kAuthored)) {
        line += " authored";
      }
      if (has(DepGraph::DependencySource::kSpillFootprint)) {
        line += " footprint";
      }
      if (has(DepGraph::DependencySource::kDynamicReference)) {
        line += " learned";
      }
      lines.push_back(std::move(line));
    }
  }
  range_dependencies_.for_each_distinct_range(
      [&lines](std::uint32_t range_id, const CellRangeDependency& range, const std::vector<CellNodeId>& owners) {
        (void)range_id;
        std::vector<CellNodeId> sorted = owners;
        sort_cell_ids(sorted);
        std::string line = "rect " + range_text(range) + " owners";
        for (const CellNodeId owner : sorted) {
          line += ' ' + cell_text(owner);
        }
        lines.push_back(std::move(line));
      });
  for (std::uint16_t sheet = 0; sheet < kRangeNodeSheetId; ++sheet) {
    if (!referenced_cells_.references_sheet(sheet)) {
      continue;
    }
    referenced_cells_.for_each_in(sheet, 0U, 0U, a1::kMaxRows - 1U, a1::kMaxCols - 1U,
                                  [&lines, sheet](std::uint32_t row, std::uint32_t col) {
                                    lines.push_back("referenced " + cell_text(CellNodeId{sheet, row, col}));
                                  });
  }
  volatiles_.for_each([&](CellNodeId cell) {
    lines.push_back("volatile " + cell_text(cell) +
                    (volatiles_.contains_dynamic_reference(cell) ? " dynamic" : " value"));
  });
  for (std::size_t sheet = 0; potential_spill_producers_.has_sheet(sheet); ++sheet) {
    for (const auto& [cell, potential] : potential_spill_producers_.on_sheet(sheet)) {
      lines.push_back("spill " + cell_text(cell) + ' ' + std::to_string(static_cast<int>(potential)));
    }
  }
  formula_tags_.append_digest(lines);
  sort_by_index(lines, [](const std::string& lhs, const std::string& rhs) { return lhs < rhs; });
  std::string digest;
  for (const std::string& line : lines) {
    digest += line;
    digest += '\n';
  }
  return digest;
}

void RecalcEngine::FormulaTags::append_digest(std::vector<std::string>& lines) const {
  for (const CellNodeId cell : external_name_callers) {
    lines.push_back("external " + cell_text(cell));
  }
  for (const CellNodeId cell : pivot_data_readers) {
    lines.push_back("pivotdata " + cell_text(cell));
  }
  for (const CellNodeId cell : host_thread_affine_cells) {
    lines.push_back("affine " + cell_text(cell));
  }
  name_readers.for_each([&lines](CellNodeId reader, std::int32_t scope, const std::string& key) {
    lines.push_back("name " + cell_text(reader) + ' ' + std::to_string(scope) + ' ' + key);
  });
  table_readers.for_each([&lines](CellNodeId reader, std::int32_t scope, const std::string& key) {
    (void)scope;
    lines.push_back("table " + cell_text(reader) + ' ' + key);
  });
  for (const CellNodeId cell : this_row_readers) {
    lines.push_back("this-row " + cell_text(cell));
  }
  for (const RegisteredThreeDSpan& entry : three_d_span_dependencies) {
    lines.push_back("span " + cell_text(entry.owner) + ' ' + std::to_string(entry.span.sheet_first) + ':' +
                    std::to_string(entry.span.sheet_last));
  }
}

std::vector<CellNodeId> RecalcEngine::FormulaTags::rekey(const CellRelocation& relocation) {
  move_and_compact(three_d_span_dependencies,
                   [&relocation](RegisteredThreeDSpan& entry) { return relocation.relocate(entry.owner); });
  (void)relocate_keys(three_d_span_owners, relocation);
  (void)relocate_keys(external_name_callers, relocation);
  (void)relocate_keys(pivot_data_readers, relocation);
  (void)relocate_keys(host_thread_affine_cells, relocation);
  name_readers.rekey(relocation);
  table_readers.rekey(relocation);
  // A this-row reference resolves against the reader's own row, which the cell rule does not follow when the
  // reader moves and its table does not.
  std::vector<CellNodeId> moved_readers;
  for (const CellNodeId cell : this_row_readers) {
    CellNodeId moved = cell;
    if (relocation.relocate(moved) && moved != cell) {
      moved_readers.push_back(moved);
    }
  }
  (void)relocate_keys(this_row_readers, relocation);
  return moved_readers;
}

std::vector<CellNodeId> RecalcEngine::LockedMutator::rekey_for_structural_edit(
    std::uint16_t sheet_id, const StructuralEdit& edit, const std::vector<CellNodeId>& reregister,
    const std::vector<CellNodeId>& rewritten) const {
  return engine_.rekey_for_structural_edit_locked(sheet_id, edit, reregister, rewritten);
}

void RecalcEngine::LockedMutator::finish_structural_edit(const Workbook& workbook) const {
  engine_.finish_structural_edit_locked(workbook);
}

std::vector<CellNodeId> RecalcEngine::LockedMutator::dependents_of_names(const std::vector<NameRefKey>& names) const {
  return engine_.dependents_of_names_locked(names);
}

std::vector<CellNodeId> RecalcEngine::LockedMutator::dependents_of_tables(
    const std::vector<std::string>& tables) const {
  return engine_.dependents_of_tables_locked(tables);
}

std::vector<CellNodeId> RecalcEngine::dependents_of_names(const std::vector<NameRefKey>& names) const {
  std::lock_guard<std::mutex> guard(mutex_);
  return dependents_of_names_locked(names);
}

void RecalcEngine::LockedMutator::rename_table_readers(const std::string& from, const std::string& to) const {
  engine_.formula_tags_.table_readers.rename_key(0, from, to);
}

std::vector<CellNodeId> RecalcEngine::dependents_of_tables(const std::vector<std::string>& tables) const {
  std::lock_guard<std::mutex> guard(mutex_);
  return dependents_of_tables_locked(tables);
}

std::vector<CellNodeId> RecalcEngine::dependents_of_names_locked(const std::vector<NameRefKey>& names) const {
  std::vector<CellNodeId> readers;
  for (const NameRefKey& name : names) {
    formula_tags_.name_readers.append_readers(name.scope, name.name, readers);
  }
  sort_unique_cell_ids(readers);
  return readers;
}

std::vector<CellNodeId> RecalcEngine::dependents_of_tables_locked(const std::vector<std::string>& tables) const {
  std::vector<CellNodeId> readers;
  for (const std::string& table : tables) {
    formula_tags_.table_readers.append_readers(0, table, readers);
  }
  sort_unique_cell_ids(readers);
  return readers;
}

void RecalcEngine::LockedMutator::drop_learned_dependencies() const {
  engine_.graph_.clear_all_dynamic_dependencies();
  engine_.learned_ranges_.clear();
}

std::vector<CellNodeId> RecalcEngine::rekey_for_structural_edit_locked(std::uint16_t sheet_id,
                                                                       const StructuralEdit& edit,
                                                                       const std::vector<CellNodeId>& reregister,
                                                                       const std::vector<CellNodeId>& rewritten) {
  const CellRelocation relocation{sheet_id, &apply_structural_edit, &edit};
  graph_.begin_revision_batch();
  graph_.advance_revision();

  // Formulas that register again start from nothing, so no reshaped rectangle or #REF! target survives here.
  for (const CellNodeId cell : reregister) {
    forget_referenced_cells_locked(cell);
    graph_.clear_dependencies_of(cell);
    drop_cell_registrations_locked(cell);
  }
  for (const CellNodeId cell : rewritten) {
    graph_.clear_dynamic_dependencies_of(cell);
    (void)learned_ranges_.erase_owner(cell);
  }
  // A removed cell wakes its readers and range watchers, as an unregistration does.
  const DepGraph::CellRelocationScan scan = graph_.scan_relocation(relocation);
  for (const CellNodeId cell : scan.removed) {
    for (const CellNodeId dependent : graph_.dependents(cell)) {
      dirty_.mark(dependent);
    }
    mark_range_dependents_dirty_locked(cell);
    forget_reader_counts_locked(cell);
    graph_.remove_node(cell);
  }

  std::vector<std::pair<std::uint32_t, CellRangeDependency>> moves;
  range_dependencies_.for_each_distinct_range(
      [&](std::uint32_t range_id, const CellRangeDependency& range, const std::vector<CellNodeId>& owners) {
        (void)owners;
        if (range.sheet_id != sheet_id) {
          return;
        }
        CellRangeDependency moved;
        switch (classify_range(range, edit, &moved)) {
          case RangeFate::kUntouched:
            break;
          case RangeFate::kTranslated:
            moves.emplace_back(range_id, moved);
            break;
          case RangeFate::kKept:
            rekeyed_ranges_.push_back(range_id);
            break;
          case RangeFate::kReshaped:
            assert(false && "a rectangle the edit reshapes belongs to formulas that register again");
            break;
        }
      });
  range_dependencies_.move_ranges(moves);
  range_dependencies_.rekey_owners(relocation);
  // An observed rectangle moves with its cells: a reader through a defined name keeps its own text.
  moves.clear();
  observers_.for_each_distinct_range(
      [&](std::uint32_t range_id, const CellRangeDependency& range, const std::vector<CellNodeId>& owners) {
        (void)owners;
        if (range.sheet_id != sheet_id) {
          return;
        }
        CellRangeDependency moved;
        const RangeFate fate = classify_range(range, edit, &moved);
        assert(fate != RangeFate::kReshaped && "an observed rectangle the edit reshapes registers again");
        if (fate == RangeFate::kTranslated) {
          moves.emplace_back(range_id, moved);
        }
      });
  observers_.move_ranges(moves);
  observers_.rekey_owners(relocation);
  // A learned rectangle moves with its cells until its reader runs again and replaces it. One the edit reshapes is
  // dropped first, so nothing moves onto its old extent, and its reader runs again to learn the new one.
  std::vector<CellNodeId> relearn;
  learned_ranges_.for_each_distinct_range(
      [&](std::uint32_t range_id, const CellRangeDependency& range, const std::vector<CellNodeId>& owners) {
        (void)range_id;
        CellRangeDependency moved;
        if (range.sheet_id == sheet_id && classify_range(range, edit, &moved) == RangeFate::kReshaped) {
          relearn.insert(relearn.end(), owners.begin(), owners.end());
        }
      });
  sort_unique_cell_ids(relearn);
  for (const CellNodeId reader : relearn) {
    (void)learned_ranges_.erase_owner(reader);
    dirty_.mark(reader);
  }
  moves.clear();
  learned_ranges_.for_each_distinct_range(
      [&](std::uint32_t range_id, const CellRangeDependency& range, const std::vector<CellNodeId>& owners) {
        (void)owners;
        CellRangeDependency moved;
        if (range.sheet_id == sheet_id && classify_range(range, edit, &moved) == RangeFate::kTranslated) {
          moves.emplace_back(range_id, moved);
        }
      });
  learned_ranges_.move_ranges(moves);
  learned_ranges_.rekey_owners(relocation);
  graph_.rekey_cells(relocation, scan.moved);

  referenced_cells_.rekey(relocation);
  const std::vector<CellNodeId> moved_this_row_readers = formula_tags_.rekey(relocation);
  potential_spill_producers_.rekey(relocation);
  volatiles_.rekey(relocation);
  volatile_reads_.rekey(relocation);
  (void)relocate_keys(closure_candidates_, relocation);
  (void)relocate_keys(unresolved_cycle_cells_, relocation);
  (void)relocate_keys(cycle_readers_, relocation);
  (void)relocate_keys(kept_cycle_cells_, relocation);
  dirty_.rekey(relocation);
  graph_.end_revision_batch();

  std::vector<CellNodeId> registered_again;
  registered_again.reserve(reregister.size());
  for (CellNodeId cell : reregister) {
    if (relocation.relocate(cell)) {
      registered_again.push_back(cell);
    }
  }
  registered_again.insert(registered_again.end(), moved_this_row_readers.begin(), moved_this_row_readers.end());
  sort_unique_cell_ids(registered_again);
  return registered_again;
}

void RecalcEngine::finish_structural_edit_locked(const Workbook& /*workbook*/) {
  graph_.begin_revision_batch();
  for (const std::uint32_t range_id : rekeyed_ranges_) {
    // A cell moved into the rectangle can close a cycle through it that no registration reports. An id released
    // by a re-registration may since have been reused, and then has no owners or its new owner's.
    for (const CellNodeId owner : range_dependencies_.owners_of(range_id)) {
      note_closure_candidate_locked(owner);
    }
  }
  rekeyed_ranges_.clear();
  graph_.end_revision_batch();
}

}  // namespace formulon::eval
