//
// Entry-time evaluation for `RecalcEngine`: `evaluate_entered_cell`.

#include <cassert>
#include <mutex>
#include <unordered_set>

#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "eval/recalc_reentry.h"
#include "eval/spill_release.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/status_macros.h"
#include "workbook.h"

namespace formulon::eval {
namespace {

const char* const kArenaExhaustedEntry = "evaluation arena exhausted during formula entry";

}  // namespace

Expected<void, Error> RecalcEngine::evaluate_entered_cell(Workbook& workbook, const FunctionRegistry& registry,
                                                          CellNodeId cell) {
  assert(!detail::in_engine_reentry_scope());
  detail::RecalcReentryGuard reentry_guard;
  assert(!detail::g_in_host_callback);
  std::lock_guard<std::mutex> guard(mutex_);
  const HostFailureLog::Scope host_failures(host_failures_);
  RecalcStats stats;
  detail::SpillReleaseQueue release_queue{&workbook};
  DynamicReadPass dynamic(*this, workbook);
  // No cycle tracking: a cell that reads itself reads its prior value, as the entry does once.
  const std::unordered_set<CellNodeId, CellNodeIdHash> observed;
  const SerialEvalPass pass{
      workbook, registry, dynamic, &detail::queue_spill_release, &release_queue, stats, kArenaExhaustedEntry,
      *arena_,  observed};
  RETURN_IF_ERROR(evaluate_formula_cell_locked(pass, cell));
  mark_spill_release_wave_locked(dynamic.take_spill_retries(release_queue));
  return {};
}

}  // namespace formulon::eval
