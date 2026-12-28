//
// Per-thread re-entrancy flags shared between the serial and parallel recalc
// entry points and the host-function call path. A nested invocation on the
// same thread (a progress callback, or a host function callback, that calls
// back into `Workbook::recalc()` / `recalc_parallel()`) trips a flag and
// surfaces `kGraphRecalcReentrant` rather than deadlocking on the engine mutex.
//
// The flags are `inline thread_local`: one logical variable shared across all
// translation units, with a per-thread instance. Both the parallel scheduler
// and `RecalcEngine::recalc` consult `in_engine_reentry_scope()` so a callback
// issued from inside a parallel pass cannot re-enter the serial engine, and
// vice versa.

#ifndef FORMULON_EVAL_RECALC_REENTRY_H_
#define FORMULON_EVAL_RECALC_REENTRY_H_

#include <string>
#include <string_view>

#include "utils/error.h"

namespace formulon {
namespace eval {
namespace detail {

inline thread_local bool g_in_recalc = false;

/// Set while this thread runs a host function's callback or its user-data
/// release, in any evaluation context.
inline thread_local bool g_in_host_callback = false;

/// RAII guard that scopes `g_in_recalc` to a recalc invocation. Captures
/// the prior value so it restores correctly even when nested invocations
/// are blocked further up the stack.
struct RecalcReentryGuard {
  bool prev;
  RecalcReentryGuard() noexcept : prev(g_in_recalc) { g_in_recalc = true; }
  ~RecalcReentryGuard() { g_in_recalc = prev; }
  RecalcReentryGuard(const RecalcReentryGuard&) = delete;
  RecalcReentryGuard& operator=(const RecalcReentryGuard&) = delete;
  RecalcReentryGuard(RecalcReentryGuard&&) = delete;
  RecalcReentryGuard& operator=(RecalcReentryGuard&&) = delete;
};

/// RAII guard that scopes `g_in_host_callback` to one host callback
/// invocation, restoring the prior value on exit.
struct HostCallbackScope {
  bool prev;
  HostCallbackScope() noexcept : prev(g_in_host_callback) { g_in_host_callback = true; }
  ~HostCallbackScope() { g_in_host_callback = prev; }
  HostCallbackScope(const HostCallbackScope&) = delete;
  HostCallbackScope& operator=(const HostCallbackScope&) = delete;
  HostCallbackScope(HostCallbackScope&&) = delete;
  HostCallbackScope& operator=(HostCallbackScope&&) = delete;
};

/// True when this thread is inside a recalc or a host function callback,
/// where recalc, `ensure_calculated` and host-function registration are
/// refused with `kGraphRecalcReentrant`.
inline bool in_engine_reentry_scope() noexcept {
  return g_in_recalc || g_in_host_callback;
}

/// The `kGraphRecalcReentrant` error refusing `caller` on this thread; `refuser` names what declines the nested
/// recalc (`engine`, `scheduler`).
inline Error make_recalc_reentry_error(std::string_view caller, std::string_view refuser) {
  return make_error(FormulonErrorCode::kGraphRecalcReentrant,
                    std::string(caller) + " called from inside a recalc or a host function callback",
                    "the " + std::string(refuser) + " does not support nested recalc; the inner call is rejected");
}

}  // namespace detail
}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_RECALC_REENTRY_H_
