// Workbook calculation: recalc passes, explicit and parallel calculation, the counted-edit and edit-batch
// settle steps, and the calculation settings that invalidate context-dependent state.

#include <cstddef>
#include <cstdint>
#include <memory>
#include <mutex>
#include <optional>
#include <string>
#include <utility>
#include <vector>

#include "calc_settings.h"
#include "eval/host_tokens.h"
#include "eval/iterative_solver.h"
#include "eval/recalc_engine.h"
#include "eval/recalc_reentry.h"
#include "eval/scheduler.h"
#include "io/theme_part.h"
#include "merge_range.h"
#include "pivot/pivot_table.h"
#include "sheet.h"
#include "utils/date_time.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/heap_budget.h"
#include "utils/status_macros.h"
#include "utils/text_ops.h"
#include "workbook.h"
#include "workbook_formula_index.h"

namespace formulon {

namespace {

// A recalc or host callback on this thread may hold the engine mutex, so a nested pass is refused before locking.
std::optional<Error> recalc_reentry_error(const char* what) {
  if (!eval::detail::in_engine_reentry_scope()) {
    return std::nullopt;
  }
  return eval::detail::make_recalc_reentry_error(std::string("Workbook::") + what, "engine");
}

void accumulate_stats(eval::RecalcStats& total, const eval::RecalcStats& pass) {
  total.cells_evaluated += pass.cells_evaluated;
  total.volatile_cells += pass.volatile_cells;
  total.cycle_cells += pass.cycle_cells;
  total.iterative_cells += pass.iterative_cells;
  total.observed_cells += pass.observed_cells;
}

void accumulate_stats(eval::SchedulerStats& total, const eval::SchedulerStats& pass) {
  total.cells_evaluated += pass.cells_evaluated;
  total.sccs_processed += pass.sccs_processed;
  total.scc_nodes_considered += pass.scc_nodes_considered;
  total.parallel_steps += pass.parallel_steps;
  total.serial_fallback_steps += pass.serial_fallback_steps;
  total.cycle_recoveries += pass.cycle_recoveries;
  total.worker_threads_started += pass.worker_threads_started;
  total.worker_threads_used += pass.worker_threads_used;
}

}  // namespace

bool Workbook::has_dirty_cells() const {
  // A nested call may already hold the mutex; the engine rejects it as re-entrant.
  if (eval::detail::in_engine_reentry_scope()) {
    return false;
  }
  // Another thread's mutation writes the dirty set under the engine mutex.
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  return engine_->dirty().size() != 0U || host_tokens_->has_posts();
}

void Workbook::drain_host_results() {
  host_tokens_->drain(*engine_, picture_table_);
}

void Workbook::finish_host_recalc() {
  {
    std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
    if (engine_->dirty().size() == 0U) {
      host_tokens_->sweep();
    }
  }
  host_tokens_->flush();
}

void Workbook::invalidate_completed_host_calls() {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  host_tokens_->invalidate_completed();
  mark_all_formulas_dirty_locked(sheets_, engine_->locked_mutator());
}

bool Workbook::counts_edits() {
  if (engine_->resolve_closure_candidates()) {
    cycle_close_pending_ = true;
  }
  return cycle_close_pending_ || engine_->has_cycle_state();
}

EditCalcCounters Workbook::edit_calc_counters() const {
  return {edit_settles_, edit_passes_, engine_->closure_visits()};
}

void Workbook::inject_calc_failures_for_testing(std::uint32_t count) {
  engine_->inject_calc_failures_for_testing(count);
}

std::optional<Error> Workbook::edit_batch_error(const char* what) const {
  if (!edit_batch_open_) {
    return std::nullopt;
  }
  return make_error(FormulonErrorCode::kPreconditionFailed,
                    std::string("Workbook::") + what + " is not available inside an edit batch",
                    "an edit batch admits cell writes only until it ends");
}

Expected<void, Error> Workbook::begin_counted_edit(const eval::FunctionRegistry& registry, EditSettle settle) {
  if (auto reentry = recalc_reentry_error("begin_counted_edit")) {
    return *reentry;
  }
  if (auto batch = edit_batch_error("begin_counted_edit")) {
    return *batch;
  }
  calc_aborted_ = false;
  if (settle != EditSettle::kNever && calc_mode_ != CalcMode::kManual && has_dirty_cells() &&
      (counts_edits() || settle == EditSettle::kBeforeClosing)) {
    ++edit_settles_;
    (void)calculate(registry, {"begin_counted_edit", false, CyclePass::kSkip});
  }
  load_calculation_ = LoadCalculation::kNone;
  dirty_marks_before_edit_ = engine_->dirty_mark_count();
  return {};
}

Expected<void, Error> Workbook::finish_counted_edit(const eval::FunctionRegistry& registry, EditPasses passes,
                                                    bool applied) {
  // An aborted settle ends calculation for this edit; its cells stay dirty.
  if (calc_mode_ == CalcMode::kManual || calc_aborted_) {
    return {};
  }
  const bool dirtied = engine_->dirty_mark_count() != dirty_marks_before_edit_;
  if (!applied) {
    if (dirtied && counts_edits() && has_dirty_cells()) {
      ++edit_settles_;
      (void)calculate(registry, {"finish_counted_edit", false, CyclePass::kSkip});
    }
    return {};
  }
  const unsigned count = passes.if_dirtied ? (dirtied ? 1U : 0U) : passes.fixed;
  edit_uncalculated_ = edit_uncalculated_ || count != 0U;
  if (counts_edits()) {
    for (unsigned pass = 0; pass < count && !calc_aborted_; ++pass) {
      ++edit_passes_;
      RETURN_IF_ERROR(calculate(registry, {"finish_counted_edit", false, CyclePass::kRun}));
    }
  }
  return {};
}

Expected<void, Error> Workbook::begin_cell_edit(const eval::FunctionRegistry& registry, EditSettle settle) {
  if (!edit_batch_open_) {
    return begin_counted_edit(registry, settle);
  }
  if (auto reentry = recalc_reentry_error("begin_cell_edit")) {
    return *reentry;
  }
  return {};
}

Expected<void, Error> Workbook::finish_cell_edit(const eval::FunctionRegistry& registry, EditPasses passes,
                                                 bool applied) {
  if (edit_batch_open_) {
    return {};
  }
  return finish_counted_edit(registry, passes, applied);
}

Expected<void, Error> Workbook::begin_edit_batch(const eval::FunctionRegistry& registry) {
  if (auto reentry = recalc_reentry_error("begin_edit_batch")) {
    return *reentry;
  }
  if (edit_batch_open_) {
    return make_error(FormulonErrorCode::kPreconditionFailed, "Workbook::begin_edit_batch called inside an edit batch",
                      "edit batches do not nest");
  }
  RETURN_IF_ERROR(begin_counted_edit(registry, EditSettle::kWhenCounting));
  edit_batch_open_ = true;
  edit_batch_entries_.clear();
  return {};
}

Expected<void, Error> Workbook::end_edit_batch(const eval::FunctionRegistry& registry) {
  if (auto reentry = recalc_reentry_error("end_edit_batch")) {
    return *reentry;
  }
  if (!edit_batch_open_) {
    return make_error(FormulonErrorCode::kPreconditionFailed, "Workbook::end_edit_batch called without an edit batch",
                      "begin_edit_batch opens one");
  }
  edit_batch_open_ = false;
  const std::vector<EnteredCell> entries = std::move(edit_batch_entries_);
  edit_batch_entries_.clear();
  if (calc_mode_ == CalcMode::kManual) {
    // Every write lands first, then each entered formula reads what the batch left, as a range write does.
    for (const EnteredCell& entry : entries) {
      RETURN_IF_ERROR(evaluate_formula_entry(registry, entry.sheet, entry.row, entry.col));
    }
  }
  return finish_counted_edit(registry, EditPasses{1U, false}, true);
}

Expected<void, Error> Workbook::finish_formula_entry(const eval::FunctionRegistry& registry, bool applied,
                                                     std::size_t sheet_index, const MergeRange& anchors) {
  if (calc_mode_ != CalcMode::kManual || !applied) {
    return finish_cell_edit(registry, EditPasses{1U, false}, applied);
  }
  if (auto reentry = recalc_reentry_error("finish_formula_entry")) {
    return *reentry;
  }
  for (std::uint32_t row = anchors.first_row; row <= anchors.last_row; ++row) {
    for (std::uint32_t col = anchors.first_col; col <= anchors.last_col; ++col) {
      const Cell* cell = sheets_[sheet_index].cell_at(row, col);
      if (cell == nullptr || cell->formula_text.empty()) {
        continue;
      }
      if (edit_batch_open_) {
        edit_batch_entries_.push_back(EnteredCell{sheet_index, row, col});
      } else {
        RETURN_IF_ERROR(evaluate_formula_entry(registry, sheet_index, row, col));
      }
    }
  }
  return {};
}

Expected<void, Error> Workbook::evaluate_formula_entry(const eval::FunctionRegistry& registry, std::size_t sheet_index,
                                                       std::uint32_t row, std::uint32_t col) {
  RETURN_IF_ERROR(check_heap());
  const eval::RecalcEngine::UncountedDirtyMarks marks(*engine_);
  const HostRecalcExit exit{*this};
  return engine_->evaluate_entered_cell(*this, registry, make_node(sheet_index, row, col));
}

Expected<void, Error> Workbook::check_room_for_calculation(const CalcRequest& request) const {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  std::size_t formulas = 0;
  for (const Sheet& sheet : sheets_) {
    formulas += sheet.formula_cell_count();
  }
  // An explicit pass searches the whole graph for the cycles it iterates.
  const bool whole =
      request.full || (request.cycle_pass == CyclePass::kRun && engine_->iterative_options().runs_passes());
  return engine_->locked_mutator().check_room_for_pass(formulas, whole, request.parallel != nullptr);
}

Expected<void, Error> Workbook::calculate(const eval::FunctionRegistry& registry, const CalcRequest& request) {
  if (auto reentry = recalc_reentry_error(request.entry)) {
    return *reentry;
  }
  if (auto batch = edit_batch_error(request.entry)) {
    return *batch;
  }
  if (!request.room_checked) {
    RETURN_IF_ERROR(check_room_for_calculation(request));
  }
  calculate_now_ = request.calculate_now;
  const CalculationEndScope end{calculate_now_, edit_uncalculated_};
  if (engine_->consume_calc_failure_for_testing()) {
    return make_error(FormulonErrorCode::kGraphScheduleFailed, "Calculation failed before evaluation");
  }
  const eval::RecalcEngine::UncountedDirtyMarks marks(*engine_);
  const LoadCalculationScope loading(load_calculation_, !request.full, LoadCalculation::kNone);
  settle_pivot_refresh_on_load(registry);
  const eval::RecalcEngine::HostFailureLog::Scope failures(this);
  const HostRecalcExit exit{*this};
  drain_host_results();
  if (request.full) {
    invalidate_completed_host_calls();
  }
  if (request.parallel != nullptr) {
    eval::SchedulerStats pass_stats;
    const auto result = recalc_parallel_impl(registry, *request.parallel, &pass_stats, request.cycle_pass);
    if (request.stats != nullptr) {
      accumulate_stats(*request.stats, pass_stats);
    }
    RETURN_IF_ERROR(result);
  } else {
    auto result = recalc_impl(registry, request.cycle_pass);
    if (!result) {
      return result.error();
    }
    if (request.recalc_stats != nullptr) {
      accumulate_stats(*request.recalc_stats, result.value());
    }
  }
  cycle_close_pending_ = false;
  engine_->discard_closure_candidates();
  return {};
}

Expected<void, Error> Workbook::calculate_explicit(const eval::FunctionRegistry& registry, const CalcRequest& request) {
  if (request.stats != nullptr) {
    *request.stats = {};
  }
  if (auto reentry = recalc_reentry_error(request.entry)) {
    return *reentry;
  }
  if (auto batch = edit_batch_error(request.entry)) {
    return *batch;
  }
  RETURN_IF_ERROR(check_room_for_calculation(request));
  calc_aborted_ = false;
  if (request.cycle_pass == CyclePass::kRun && calc_mode_ != CalcMode::kManual && counts_edits() && has_dirty_cells()) {
    CalcRequest settle = request;
    settle.full = false;
    settle.cycle_pass = CyclePass::kSkip;
    settle.room_checked = true;
    ++edit_settles_;
    RETURN_IF_ERROR(calculate(registry, settle));
    // An aborted settle ends the call: the explicit pass does not run.
    if (calc_aborted_) {
      return {};
    }
  }
  CalcRequest pass = request;
  pass.room_checked = true;
  pass.calculate_now = !request.full && (calc_mode_ == CalcMode::kManual || !edit_uncalculated_);
  return calculate(registry, pass);
}

Expected<eval::RecalcStats, Error> Workbook::recalc(const eval::FunctionRegistry& registry, CyclePass pass) {
  eval::RecalcStats stats;
  RETURN_IF_ERROR(calculate_explicit(registry, {"recalc", false, pass, nullptr, &stats}));
  return stats;
}

template <typename Again>
Expected<void, Error> Workbook::settle_after_pass(CyclePass pass, bool had_dirty, std::size_t blocked,
                                                  std::uint64_t cells_evaluated, const eval::FunctionRegistry& registry,
                                                  Again&& again) {
  // An aborted solve ends calculation for the call: no follow-up rounds, and the data tables stay owed.
  const auto aborted = [&]() {
    if (!engine_->progress_aborted()) {
      return false;
    }
    calc_aborted_ = true;
    data_tables_pending_ = has_data_tables();
    return true;
  };
  if (aborted()) {
    return {};
  }
  // A write that dirtied only a data table's header or input cell evaluates nothing, yet changes the table; so does a
  // cycle that ran without converging, which is not counted as evaluated.
  const bool ran_cycles = pass == CyclePass::kRun && engine_->explicit_pass_ran_cycles();
  RETURN_IF_ERROR(recalc_data_tables_after_pass(had_dirty || ran_cycles || cells_evaluated != 0U, registry));
  // A blocked report projected after the pass changes cells its dependents read; each extra pass is bounded.
  for (std::size_t rounds = blocked + 1U; rounds > 0U && settle_blocked_pivots() > 0U; --rounds) {
    RETURN_IF_ERROR(again());
    if (aborted()) {
      return {};
    }
    RETURN_IF_ERROR(recalc_data_tables_after_pass(true, registry));
  }
  // A pass that leaves nothing to compute completes the book, as Excel's calculate does.
  if (!has_dirty_cells()) {
    calc_options_.calc_completed = true;
  }
  return {};
}

Expected<eval::RecalcStats, Error> Workbook::recalc_impl(const eval::FunctionRegistry& registry, CyclePass pass) {
  const bool had_dirty = has_dirty_cells();
  const std::size_t blocked = blocked_pivot_count();
  auto result = engine_->recalc(*this, registry, pass);
  if (!result) {
    return result;
  }
  RETURN_IF_ERROR(settle_after_pass(pass, had_dirty, blocked, result.value().cells_evaluated, registry,
                                    [&]() -> Expected<void, Error> {
                                      auto again = engine_->recalc(*this, registry, CyclePass::kSkip);
                                      if (!again) {
                                        return std::move(again.error());
                                      }
                                      return {};
                                    }));
  return result;
}

Expected<void, Error> Workbook::ensure_calculated(const eval::FunctionRegistry& registry) {
  // Inside a recalc or host callback a Manual book still reads as it stands; any other read is refused unlocked.
  if (eval::detail::in_engine_reentry_scope()) {
    if (calc_mode_ == CalcMode::kManual) {
      return {};
    }
    return *recalc_reentry_error("ensure_calculated");
  }
  const eval::RecalcEngine::UncountedDirtyMarks marks(*engine_);
  settle_pivot_refresh_on_load(registry);
  if (calc_mode_ == CalcMode::kManual) {
    return {};
  }
  if (auto batch = edit_batch_error("ensure_calculated")) {
    return *batch;
  }
  if (!has_dirty_cells() && (!data_tables_pending_ || calc_mode_ == CalcMode::kAutoNoTable)) {
    return {};
  }
  return calculate(registry, {"ensure_calculated", false, CyclePass::kSkip});
}

Expected<void, Error> Workbook::recalc_parallel(const eval::FunctionRegistry& registry,
                                                const eval::SchedulerConfig& cfg, eval::SchedulerStats* stats) {
  return calculate_explicit(registry, {"recalc_parallel", false, CyclePass::kRun, &cfg, nullptr, stats});
}

Expected<void, Error> Workbook::recalc_parallel_impl(const eval::FunctionRegistry& registry,
                                                     const eval::SchedulerConfig& cfg, eval::SchedulerStats* stats,
                                                     CyclePass pass) {
  eval::SchedulerStats local_stats;
  eval::SchedulerStats& pass_stats = stats != nullptr ? *stats : local_stats;
  const bool had_dirty = has_dirty_cells();
  const std::size_t blocked = blocked_pivot_count();
  RETURN_IF_ERROR(eval::recalc_parallel_impl(*this, registry, cfg, &pass_stats, *engine_, pass));
  return settle_after_pass(
      pass, had_dirty, blocked, pass_stats.cells_evaluated, registry, [&]() -> Expected<void, Error> {
        eval::SchedulerStats again;
        return eval::recalc_parallel_impl(*this, registry, cfg, &again, *engine_, CyclePass::kSkip);
      });
}

Expected<eval::RecalcStats, Error> Workbook::recalc_full(const eval::FunctionRegistry& registry) {
  eval::RecalcStats stats;
  RETURN_IF_ERROR(calculate_explicit(registry, {"recalc_full", true, CyclePass::kRun, nullptr, &stats}));
  return stats;
}

Expected<void, Error> Workbook::recalc_full_parallel(const eval::FunctionRegistry& registry,
                                                     const eval::SchedulerConfig& cfg, eval::SchedulerStats* stats) {
  return calculate_explicit(registry, {"recalc_full_parallel", true, CyclePass::kRun, &cfg, nullptr, stats});
}

namespace {

void invalidate_context_dependent_state_locked(std::vector<Sheet>& sheets,
                                               const eval::RecalcEngine::LockedMutator& mutator) {
  for (Sheet& sheet : sheets) {
    for (const std::unique_ptr<pivot::PivotTable>& table : sheet.mutable_pivot_tables()) {
      if (table == nullptr) {
        continue;
      }
      table->clear_last_result();
      table->clear_span_authored();
    }
  }
  mark_all_formulas_dirty_locked(sheets, mutator);
}

}  // namespace

void Workbook::set_excel_profile(ExcelProfile profile) {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  if (same_profile(excel_profile_, profile)) {
    return;
  }
  excel_profile_ = profile;
  io::resolve_scheme_font_names(*this);
  invalidate_context_dependent_state_locked(sheets_, engine_->locked_mutator());
}

Expected<void, Error> Workbook::check_compatibility_version(std::uint32_t version) {
  if (version < 1U || version > 3U) {
    return make_error(FormulonErrorCode::kInvalidArgument, "version must be 1, 2 or 3");
  }
  return Expected<void, Error>::Ok();
}

Expected<void, Error> Workbook::set_compatibility_version(std::uint32_t version) {
  RETURN_IF_ERROR(check_compatibility_version(version));
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  if (version == compatibility_version()) {
    return Expected<void, Error>::Ok();
  }
  if (!compat_set_version_.has_value() && !compat_warn_below_version_.has_value()) {
    compat_warn_below_version_ = 2U;
  }
  const TextIndexUnit previous_unit = text_index_unit();
  compat_set_version_ = version;
  if (text_index_unit() != previous_unit) {
    invalidate_context_dependent_state_locked(sheets_, engine_->locked_mutator());
  }
  return Expected<void, Error>::Ok();
}

void Workbook::set_iterative_options(IterativeOptions opts) {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  const IterativeOptions previous = engine_->iterative_options();
  const bool changed = previous.enabled != opts.enabled || previous.max_iterations != opts.max_iterations ||
                       previous.max_change != opts.max_change;
  engine_->set_iterative_options(opts);
  if (changed) {
    mark_all_formulas_dirty_locked(sheets_, engine_->locked_mutator());
  }
}

void Workbook::set_date1904(bool value) {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  if (date1904_ == value) {
    return;
  }
  date1904_ = value;
  invalidate_context_dependent_state_locked(sheets_, engine_->locked_mutator());
}

void Workbook::set_pinned_now(date_time::CivilTime value) {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  if (pinned_now_.has_value() && date_time::same_civil_time(*pinned_now_, value)) {
    return;
  }
  pinned_now_ = value;
  invalidate_context_dependent_state_locked(sheets_, engine_->locked_mutator());
}

void Workbook::clear_pinned_now() {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  if (!pinned_now_.has_value()) {
    return;
  }
  pinned_now_.reset();
  invalidate_context_dependent_state_locked(sheets_, engine_->locked_mutator());
}

const IterativeOptions& Workbook::iterative_options() const noexcept {
  return engine_->iterative_options();
}

Expected<eval::RecalcStats, Error> Workbook::partial_recalc(const eval::FunctionRegistry& registry,
                                                            const eval::SheetCellRange& viewport) {
  if (auto reentry = recalc_reentry_error("partial_recalc")) {
    return *reentry;
  }
  if (auto batch = edit_batch_error("partial_recalc")) {
    return *batch;
  }
  // The cells outside the viewport stay to be calculated.
  const LoadCalculationScope loading(load_calculation_, true, load_calculation_);
  const eval::RecalcEngine::HostFailureLog::Scope failures(this);
  const HostRecalcExit exit{*this};
  drain_host_results();
  const bool had_dirty = has_dirty_cells();
  auto result = engine_->partial_recalc(*this, registry, viewport);
  // The pass unmarks cells a data table reads, so the next full pass is told the tables are owed.
  if ((had_dirty || (result && result.value().cells_evaluated != 0U)) && has_data_tables()) {
    data_tables_pending_ = true;
  }
  return result;
}

void Workbook::set_iterative_progress(eval::IterativeProgressCb cb, void* user_data) noexcept {
  engine_->set_iterative_progress(cb, user_data);
}

void Workbook::mark_row_visibility_dependents_dirty() {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  mark_row_visibility_dependents_dirty_locked(sheets_, engine_->locked_mutator(), defined_names_);
}

void Workbook::mark_all_formulas_dirty() {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  mark_all_formulas_dirty_locked(sheets_, engine_->locked_mutator());
}

void Workbook::mark_pivot_data_readers_dirty() {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  engine_->locked_mutator().mark_pivot_data_readers_dirty();
}

}  // namespace formulon
