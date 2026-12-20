//
// Implementation of `evaluate_cell_for_recalc`. See `cell_evaluator.h`
// for the contract and the rationale for centralising this logic.

#include "eval/cell_evaluator.h"

#include <algorithm>
#include <cassert>
#include <cstddef>
#include <cstdint>
#include <cstring>
#include <memory>
#include <optional>
#include <string_view>
#include <unordered_map>
#include <unordered_set>
#include <utility>
#include <vector>

#include "cell.h"
#include "eval/array_alloc.h"
#include "eval/builtin_names.h"
#include "eval/dep_graph.h"
#include "eval/dynamic_read_log.h"
#include "eval/error_origin.h"
#include "eval/eval_context.h"
#include "eval/eval_state.h"
#include "eval/function_registry.h"
#include "eval/host_call.h"
#include "eval/host_tokens.h"
#include "eval/iterative_solver.h"
#include "eval/recalc_engine.h"
#include "eval/spill_committer.h"
#include "eval/tree_walker.h"
#include "eval/tree_walker/broadcast.h"
#include "parser/ast.h"
#include "parser/parser.h"
#include "sheet.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/formula_text.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {

namespace {

// Fills a legacy array formula's `rows` x `cols` block from `result` by
// Excel's array fill rule: a scalar or a one-cell axis repeats across the
// block, and a position the result cannot supply is #N/A.
Value fit_array_block(const Value& result, std::uint32_t rows, std::uint32_t cols, Arena& arena) {
  Value scalar_slot = Value::blank();
  const ArrayView view = as_array_view(result, &scalar_slot);
  Value* buf = nullptr;
  ArrayValue* out = allocate_array_value(rows, cols, arena, buf);
  if (out == nullptr) {
    return Value::error(ErrorCode::Num);
  }
  std::size_t i = 0;
  for (std::uint32_t r = 0; r < rows; ++r) {
    for (std::uint32_t c = 0; c < cols; ++c, ++i) {
      const Value* cell = broadcast_cell(view, r, c);
      buf[i] = cell != nullptr ? *cell : Value::error(ErrorCode::NA);
    }
  }
  return Value::array(out);
}

class ComponentReadRecorder {
 public:
  ComponentReadRecorder(const Workbook& workbook, const std::vector<CellNodeId>& cells)
      : workbook_(workbook), cells_(cells) {
    trace_.local_reads.resize(cells.size());
    trace_.regions.resize(cells.size());
    trace_.marking_reads.resize(cells.size());
    trace_.marking_regions.resize(cells.size());
    for (std::size_t i = 0; i < cells_.size(); ++i) {
      const CellNodeId cell = cells_[i];
      positions_.emplace(cell, i);
      if (cell.sheet_id < workbook_.sheet_count()) {
        observer_.observe_reads_of(&workbook_.sheet(cell.sheet_id), cell.row, cell.col, i);
      }
    }
  }

  Value evaluate(std::size_t index, CyclicComponentEvaluator& evaluator) {
    if (index >= cells_.size()) {
      return Value::blank();
    }
    observer_.clear_observed_reads();
    const Value value = evaluator.evaluate(cells_[index], &observer_);
    trace_.local_reads[index] = observer_.observed_reads();
    trace_.regions[index] = observer_.observed_ranges();
    trace_.marking_reads[index] = observer_.marking_reads();
    trace_.marking_regions[index] = observer_.marking_ranges();
    return value;
  }

  Value evaluate(CellNodeId cell, CyclicComponentEvaluator& evaluator) {
    const auto found = positions_.find(cell);
    if (found == positions_.end()) {
      return evaluator.evaluate(cell, nullptr);
    }
    return evaluate(found->second, evaluator);
  }

  const CycleReadTrace& trace() const noexcept { return trace_; }
  CycleReadTrace take_trace() noexcept { return std::move(trace_); }

 private:
  const Workbook& workbook_;
  const std::vector<CellNodeId>& cells_;
  EvalState observer_;
  std::unordered_map<CellNodeId, std::size_t, CellNodeIdHash> positions_;
  CycleReadTrace trace_;
};

}  // namespace

std::vector<CellNodeId> CycleReadTrace::readers(const RecalcEngine& engine, const Workbook& workbook,
                                                const std::vector<CellNodeId>& cells,
                                                const std::vector<CellNodeId>& members) const {
  const std::size_t count = cells.size();
  const bool marking = engine.iterative_options().runs_passes();
  const auto& reads_of = marking ? marking_reads : local_reads;
  const auto& regions_of = marking ? marking_regions : regions;
  std::unordered_set<CellNodeId, CellNodeIdHash> member_set(members.begin(), members.end());
  std::vector<bool> is_member(count, false);
  std::vector<bool> is_reader(count, false);
  std::vector<std::vector<std::size_t>> readers_by_input(count);
  std::vector<std::size_t> pending;

  for (std::size_t i = 0; i < count; ++i) {
    is_member[i] = member_set.count(cells[i]) != 0U;
  }
  for (std::size_t i = 0; i < count; ++i) {
    if (is_member[i]) {
      continue;
    }
    if (i < reads_of.size()) {
      for (const std::size_t read : reads_of[i]) {
        if (read >= count) {
          continue;
        }
        if (is_member[read]) {
          if (!is_reader[i]) {
            is_reader[i] = true;
            pending.push_back(i);
          }
        } else {
          readers_by_input[read].push_back(i);
        }
      }
    }
    if (i < regions_of.size()) {
      for (const ObservedReadRegion& region : regions_of[i]) {
        if (region.sheet_id >= workbook.sheet_count()) {
          continue;
        }
        if (engine.cycle_hit_in_range_locked(region.sheet_id, region.rect)) {
          if (!is_reader[i]) {
            is_reader[i] = true;
            pending.push_back(i);
          }
          break;
        }
      }
    }
  }

  for (std::size_t head = 0; head < pending.size(); ++head) {
    for (const std::size_t reader : readers_by_input[pending[head]]) {
      if (!is_reader[reader]) {
        is_reader[reader] = true;
        pending.push_back(reader);
      }
    }
  }

  std::vector<CellNodeId> result;
  for (std::size_t i = 0; i < count; ++i) {
    if (is_reader[i]) {
      result.push_back(cells[i]);
    }
  }
  return result;
}

Value stamp_picture_origins(Value v, Arena& arena) {
  if (v.is_picture()) {
    return v.with_picture_origin(kFormulaResultPictureOrigin);
  }
  if (!v.is_array()) {
    return v;
  }
  const ArrayValue& array = *v.as_array();
  const std::size_t n = static_cast<std::size_t>(array.rows) * array.cols;
  if (std::none_of(array.cells, array.cells + n, [](const Value& cell) { return cell.is_picture(); })) {
    return v;
  }
  return map_array_with(
      array, [](const Value& cell) { return cell.with_picture_origin(kFormulaResultPictureOrigin); }, arena);
}

CellResult classify_cell_result(const Sheet& sheet, std::uint32_t row, std::uint32_t col, Value value) {
  CellResult result;
  result.value = value;
  if (!value.is_error()) {
    return result;
  }
  const ErrorCode code = value.as_error();
  if (code == ErrorCode::Spill) {
    if (!sheet.blocked_spill_footprint_at(row, col).has_value()) {
      result.detail = CellErrorDetail{ErrorCode::Spill, CellErrorDetail::Shape::kPropagated, 0U, 0U};
    }
  } else if (code == ErrorCode::Calc || code == ErrorCode::Value || code == ErrorCode::Name || code == ErrorCode::NA) {
    result.detail = carried_error_detail(value);
    if (!result.detail.has_value() && code == ErrorCode::Calc && error_origin() != ErrorOrigin::kUnknown) {
      result.detail = CellErrorDetail{ErrorCode::Calc, CellErrorDetail::Shape::kPropagated, 0U, 0U};
    }
  }
  result.clear = !result.detail.has_value();
  return result;
}

void commit_cell_result(Sheet& sheet, std::uint32_t row, std::uint32_t col, const CellResult& result) {
  sheet.set_cell_cached_value(row, col, result.value);
  if (result.detail.has_value()) {
    sheet.set_error_detail(row, col, *result.detail);
  } else if (result.clear) {
    sheet.clear_error_detail(row, col);
  }
}

bool stage_formula_cell(const Sheet& sheet, std::uint32_t row, std::uint32_t col, Cell& staged,
                        const parser::AstNode** tree) {
  Sheet::CellRead read;
  sheet.read_formula_cell(row, col, read);
  if (!read.is_formula()) {
    return false;
  }
  *tree = read.tree_root();
  staged.formula_text.assign(read.formula_text());
  staged.array_block_rows = read.array_block_rows();
  staged.array_block_cols = static_cast<std::uint16_t>(read.array_block_cols());
  staged.dynamic_array = read.dynamic_array();
  return true;
}

namespace {

// Whether placing `v` at the anchor depends on regions the layer's peers place: an array claims cells, a refusal
// made here weighed the footprint against them, and an anchor holding a spill releases or keeps its region.
bool placement_depends_on_peers(const Sheet& sheet, std::uint32_t row, std::uint32_t col, const Value& v) {
  if (v.is_array()) {
    return true;
  }
  if (v.is_error() && v.as_error() == ErrorCode::Spill && error_origin() == ErrorOrigin::kRefusedHere) {
    return true;
  }
  const auto held = sheet.committed_spill_footprint_covering(row, col);
  return held.has_value() && held->anchor_row == row && held->anchor_col == col;
}

// Copies `v` into `out` so it outlives the evaluation's arena and error-origin scope.
void stage_result(const Value& v, StagedPlacement& out) {
  out.deferred = true;
  out.origin = snapshot_error_origin();
  const Value* src = &v;
  std::size_t count = 1U;
  if (v.is_array()) {
    out.is_array = true;
    out.rows = v.as_array_rows();
    out.cols = v.as_array_cols();
    src = v.as_array_cells();
    count = static_cast<std::size_t>(out.rows) * out.cols;
  }
  std::size_t bytes = 0U;
  for (std::size_t i = 0U; i < count; ++i) {
    if (src[i].is_text()) {
      bytes += src[i].as_text().size();
    }
  }
  out.text = std::make_unique<char[]>(bytes == 0U ? 1U : bytes);
  char* cursor = out.text.get();
  out.cells.reserve(count);
  for (std::size_t i = 0U; i < count; ++i) {
    Value cell = src[i];
    if (cell.is_text()) {
      const std::string_view text = cell.as_text();
      if (!text.empty()) {
        std::memcpy(cursor, text.data(), text.size());
      }
      cell = Value::text(std::string_view(cursor, text.size()));
      cursor += text.size();
    } else if (cell.error_handle() != 0U) {
      if (const std::optional<CellErrorDetail> detail = error_handle_detail(cell.error_handle()); detail.has_value()) {
        out.handle_details.emplace_back(static_cast<std::uint32_t>(i), *detail);
      }
      cell = cell.without_error_handle();
    }
    out.cells.push_back(cell);
  }
}

}  // namespace

bool staged_refusal_holds(Sheet& sheet, std::uint32_t row, std::uint32_t col, const StagedPlacement& staged) {
  if (!staged.refusal.has_value()) {
    return true;
  }
  const BlockedSpillFootprint& refused = *staged.refusal;
  const Sheet::SpillProbe probe = sheet.probe_spill_footprint(row, col, refused.rows, refused.cols);
  if (probe.admission == Sheet::SpillAdmission::kAdmissible) {
    return false;
  }
  sheet.reject_spill_footprint(row, col, refused.rows, refused.cols, probe.cause);
  return true;
}

CellResult place_staged_result(Sheet& sheet, std::uint32_t row, std::uint32_t col, StagedPlacement& staged,
                               SpillReleaseCallback release_callback, void* release_user_data) {
  const ErrorOriginScope origin_scope;
  restore_error_origin(staged.origin);
  for (const auto& [index, detail] : staged.handle_details) {
    staged.cells[index] = Value::error(staged.cells[index].as_error(), mint_error_handle(detail));
  }
  const ArrayValue array{staged.rows, staged.cols, staged.cells.data()};
  const Value v = staged.is_array ? Value::array(&array) : staged.cells.front();
  CellResult result = classify_cell_result(
      sheet, row, col, SpillCommitter(&sheet, row, col, release_callback, release_user_data).commit(v));
  result.host_touches = std::move(staged.result.host_touches);
  result.cycle_hit = staged.result.cycle_hit;
  result.volatile_hit = staged.result.volatile_hit;
  return result;
}

CellResult evaluate_cell_for_recalc(Workbook& workbook, Sheet& sheet, const Cell& cell_data, std::uint32_t row,
                                    std::uint32_t col, const FunctionRegistry& registry, Arena& arena,
                                    const EvaluateCellOptions& opts) {
  const ErrorOriginScope origin_scope;
  HostEvalScope host_scope(sheet, row, col);
  EvalState local_state;
  EvalState* state = opts.read_observer;
  if (state == nullptr && (opts.cycle_hits != nullptr || opts.volatile_hits != nullptr)) {
    state = &local_state;
  }
  if (state != nullptr) {
    state->observe_hits(opts.cycle_hits, &workbook);
    state->observe_volatile_hits(opts.volatile_hits, &workbook);
  }
  const auto capture_touches = [&host_scope, state](CellResult result) {
    result.host_touches = host_scope.take_touches();
    if (state != nullptr) {
      result.cycle_hit = state->cycle_hit();
      result.volatile_hit = state->volatile_hit();
    }
    return result;
  };
  // A worker keeps a refusal of the anchor's own footprint for the caller, who records it at the anchor's turn.
  std::optional<SpillRefusalCapture> refusal_capture;
  if (opts.staged != nullptr) {
    refusal_capture.emplace(&sheet, row, col);
  }
  // Commits the top-level result, or stages it when its placement depends on peers.
  const auto finish = [&](Value v) {
    if (opts.staged != nullptr && placement_depends_on_peers(sheet, row, col, v)) {
      stage_result(v, *opts.staged);
      opts.staged->refusal = refusal_capture->refusal();
      return capture_touches(CellResult{});
    }
    return capture_touches(classify_cell_result(
        sheet, row, col,
        SpillCommitter(&sheet, row, col, opts.spill_release_callback, opts.spill_release_user_data).commit(v)));
  };
  // Strip the leading '=' before parsing (the parser expects an expression,
  // not an assignment). `formula_text` is guaranteed non-empty by the
  // caller because we only feed formula cells through here. The shared
  // helper keeps this strip in lockstep across every recalc entry.
  const std::string_view src = strip_formula_prefix(cell_data.formula_text);

  const parser::AstNode* root = opts.tree != nullptr ? opts.tree : parse_formula_entry(src, arena);
  if (root == nullptr) {
    // Hard parse failure, or a valid prefix followed by unparseable trailing
    // tokens. Either way we refuse to evaluate a recovered prefix as if it
    // were the whole formula. #NAME? matches the existing recursive resolver
    // behaviour in `EvalContext::resolve_ref`. It is committed like any other
    // result, so a legacy array block keeps its rectangle.
    return finish(Value::error(ErrorCode::Name));
  }

  // Build an EvalContext that authorises spill writes on `sheet` and
  // anchors the formula at the cell being evaluated. The context is
  // workbook-bound and state-less, so a formula-cell read short-circuits to
  // that cell's cached value instead of recursing into its formula text.
  // Both recalc paths need that: iterative calculation reads each SCC
  // member's last committed value, and the dependency-ordered path has
  // already computed every predecessor, so recursing would re-enter the
  // tree walker once per hop and exhaust its recursion budget on a long
  // chain. Ad-hoc evaluation, which does want recursive resolution, builds
  // its own `EvalContext` rather than coming through this recalc helper.
  EvalContext ctx = EvalContext::workbook_only(workbook, sheet)
                        .with_date1904(workbook.date1904())
                        .with_pinned_now(workbook.pinned_now())
                        .with_mutable_sheet(sheet)
                        .with_spill_release_callback(opts.spill_release_callback, opts.spill_release_user_data)
                        .with_dynamic_read_callback(opts.dynamic_read_callback, opts.dynamic_read_user_data)
                        .with_formula_cell(row, col)
                        .with_stored_formula_cell();
  if (state != nullptr) {
    ctx = ctx.with_state(*state);
  }
  if (!cell_data.dynamic_array && cell_data.array_block_rows == 0U) {
    ctx = ctx.with_legacy_formula_cell();
  }

  // A legacy array formula fills its own block at a fixed size, never
  // spilling past it.
  if (cell_data.array_block_rows != 0U) {
    const Value whole = evaluate_array_formula(*root, arena, registry, ctx);
    const Value block = fit_array_block(whole, cell_data.array_block_rows, cell_data.array_block_cols, arena);
    return finish(stamp_picture_origins(block, arena));
  }
  Value result = evaluate(*root, arena, registry, ctx);
  // If the top-level evaluator produced an Array (e.g. a SEQUENCE() at the
  // anchor), commit the spill and return the anchor scalar. Mirrors the
  // logic in `EvalContext::resolve_ref` for recursive Array results.
  return finish(stamp_picture_origins(result, arena));
}

void publish_host_touches(Workbook& workbook, CellNodeId cell, const std::vector<std::uint64_t>& touches) {
  const HostEvalScope* scope = HostEvalScope::current();
  if (scope != nullptr && scope->substitution()) {
    return;
  }
  workbook.host_tokens().commit_cell(cell, touches);
}

Value CyclicComponentEvaluator::evaluate(CellNodeId cell, EvalState* observer) {
  last_cell_.reset();
  last_touches_.clear();
  if (cell.sheet_id >= workbook_.sheet_count()) {
    return Value::error(ErrorCode::Ref);
  }
  Sheet& sheet = workbook_.sheet(cell.sheet_id);
  const parser::AstNode* tree = nullptr;
  if (!stage_formula_cell(sheet, cell.row, cell.col, staged_, &tree)) {
    // No formula text: nothing to evaluate. Blank keeps a value for the
    // solver to compare against.
    return Value::blank();
  }
  // Committed Text scalars survive the reset: `set_cell_cached_value`
  // deep-copies them into the cell, and `commit_spill` does the same for
  // Array results.
  arena_.reset();
  EvaluateCellOptions opts;
  opts.spill_release_callback = release_callback_;
  opts.spill_release_user_data = release_user_data_;
  opts.read_observer = observer;
  opts.tree = tree;
  if (log_ != nullptr) {
    log_->observe(cell, ordinal_, opts, nullptr);
    log_->note_iterative_member(cell, ordinal_);
  }
  CellResult result = evaluate_cell_for_recalc(workbook_, sheet, staged_, cell.row, cell.col, registry_, arena_, opts);
  arena_exhausted_ = arena_exhausted_ || arena_.exhausted();
  if (log_ != nullptr) {
    log_->end();
  }
  last_cell_ = cell;
  last_detail_ = result.detail;
  last_touches_ = std::move(result.host_touches);
  return result.value;
}

void CyclicComponentEvaluator::commit(CellNodeId cell, Value value, bool note_wave_commit) {
  if (cell.sheet_id >= workbook_.sheet_count()) {
    return;
  }
  Sheet& sheet = workbook_.sheet(cell.sheet_id);
  std::unique_lock<std::mutex> guard;
  if (commit_mutex_ != nullptr) {
    guard = std::unique_lock<std::mutex>(*commit_mutex_);
  }
  CellResult result;
  result.value = value;
  const bool publish_touches = last_cell_ == cell;
  if (publish_touches) {
    result.detail = last_detail_;
  }
  result.clear = !result.detail.has_value();
  commit_cell_result(sheet, cell.row, cell.col, result);
  if (guard.owns_lock()) {
    guard.unlock();
  }
  if (publish_touches && !arena_.exhausted()) {
    publish_host_touches(workbook_, cell, last_touches_);
  }
  if (note_wave_commit && log_ != nullptr) {
    log_->note_commit(cell, ordinal_);
  }
}

CyclicComponentEvaluator::SolveOutcome CyclicComponentEvaluator::solve(const std::vector<CellNodeId>& cells,
                                                                       const IterativeOptions& options,
                                                                       IterativeProgressCb progress,
                                                                       void* progress_user_data) {
  ComponentReadRecorder recorder(workbook_, cells);
  // The stop test reads a spill anchor as its whole region; the solver copies each value before its next callback.
  ArrayValue region_view{0U, 0U, nullptr};
  // Assertion builds empty the view at each callback so a value kept past it reads as a changed one.
  const auto retire_view = [&]() {
#ifndef NDEBUG
    region_view = ArrayValue{0U, 0U, nullptr};
#endif
  };
  const auto as_held = [&](CellNodeId cell, Value scalar) {
    if (cell.sheet_id >= workbook_.sheet_count()) {
      return scalar;
    }
    const SpillRegion* region = workbook_.sheet(cell.sheet_id).spill_region_at_anchor(cell.row, cell.col);
    if (region == nullptr) {
      return scalar;
    }
    region_view = ArrayValue{region->rows, region->cols, region->cells.data()};
    return Value::array(&region_view);
  };
  Value evaluated = Value::blank();
  std::optional<CellNodeId> evaluated_cell;
  const IterativeOutcome iteration = run_iterative_solve(
      cells, options,
      [&](CellNodeId cell) {
        retire_view();
        if (cell.sheet_id >= workbook_.sheet_count()) {
          return Value::blank();
        }
        return as_held(cell, workbook_.sheet(cell.sheet_id).resolve_cell_value(cell.row, cell.col));
      },
      [&](CellNodeId cell) {
        retire_view();
        evaluated = recorder.evaluate(cell, *this);
        evaluated_cell = cell;
        return as_held(cell, evaluated);
      },
      // The anchor commits its own result; the evaluation already committed the region.
      [&](CellNodeId cell, Value) {
        assert(evaluated_cell.has_value() && *evaluated_cell == cell && "commit follows the evaluation of its cell");
        retire_view();
        commit(cell, evaluated);
      },
      progress, progress_user_data);
  const auto members = read_cycle_members(recorder.trace().local_reads);
  SolveOutcome outcome;
  outcome.iteration = iteration;
  outcome.trace = recorder.take_trace();
  outcome.members.reserve(members.size());
  for (const std::size_t member : members) {
    if (member < cells.size()) {
      outcome.members.push_back(cells[member]);
    }
  }
  return outcome;
}

SettleOutcome settle_component_by_reads(const std::vector<CellNodeId>& cells, CyclicComponentEvaluator& evaluator) {
  ComponentReadRecorder recorder(evaluator.workbook(), cells);
  return settle_cycle_by_reads(
      cells.size(),
      [&](std::size_t i, std::vector<std::size_t>* reads, std::vector<ObservedReadRegion>* regions) {
        const Value value = recorder.evaluate(i, evaluator);
        *reads = recorder.trace().local_reads[i];
        *regions = recorder.trace().regions[i];
        return value;
      },
      [&](std::size_t i, Value value) { evaluator.commit(cells[i], value, false); });
}

}  // namespace eval
}  // namespace formulon
