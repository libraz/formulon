//
// Host-registered functions under the parallel scheduler. A function that is
// not thread-safe runs on the calling thread only, however a formula reaches
// it (directly, through a defined name or a lambda), a thread-safe one may run
// on the workers, and the result equals the serial pass. The failure log is
// written from the workers too, so a run with a log sink is repeated.

#include <atomic>
#include <chrono>
#include <condition_variable>
#include <cstddef>
#include <cstdint>
#include <functional>
#include <memory>
#include <mutex>
#include <optional>
#include <string>
#include <string_view>
#include <thread>
#include <utility>
#include <vector>

#include "calc_settings.h"
#include "cell.h"
#include "eval/function_registry.h"
#include "eval/host_call.h"
#include "eval/host_functions.h"
#include "eval/host_tokens.h"
#include "eval/recalc_engine.h"
#include "eval/scheduler.h"
#include "gtest/gtest.h"
#include "sheet.h"
#include "utils/structured_log.h"
#include "value.h"
#include "workbook.h"

namespace formulon::eval {
namespace {

// Rows per layer: enough pooled tasks per worker, small enough for the TSan event budget.
constexpr std::uint32_t kRows = 64U;

// Keep callback-owned state outside Workbook so it remains alive through the
// destructor's cancellation callbacks.
struct PendingAsyncState {
  std::mutex mu;
  std::size_t invocations = 0U;
  std::vector<std::uint64_t> tokens;
};

HostCallOutcome CreatePendingToken(HostCall& call, void* data) {
  auto& state = *static_cast<PendingAsyncState*>(data);
  auto token = call.create_token();
  if (!token) {
    return HostCallOutcome::kFailed;
  }
  const std::lock_guard<std::mutex> guard(state.mu);
  ++state.invocations;
  state.tokens.push_back(token.value());
  return HostCallOutcome::kOk;
}

void IgnoreCancel(std::uint64_t, void*) {}

HostFunctionSpec PendingAsyncSpec(std::string name, PendingAsyncState* state, bool thread_safe,
                                  HostFunctionMode mode = HostFunctionMode::kAsync) {
  HostFunctionSpec spec;
  spec.name = std::move(name);
  spec.params.push_back(HostParamSpec{"x", std::nullopt, HostParamKind::kValue, false});
  spec.thread_safe = thread_safe;
  spec.mode = mode;
  spec.callback = &CreatePendingToken;
  spec.on_cancel = &IgnoreCancel;
  spec.user_data = state;
  return spec;
}

std::uint64_t OnlyToken(PendingAsyncState& state) {
  const std::lock_guard<std::mutex> guard(state.mu);
  return state.tokens.size() == 1U ? state.tokens[0] : 0U;
}

std::size_t InvocationCount(PendingAsyncState& state) {
  const std::lock_guard<std::mutex> guard(state.mu);
  return state.invocations;
}

enum class ClaimOutcome : std::uint8_t {
  kToken,
  kImmediate,
  kFailure,
  kTokenThenFailure,
  kPostedFinalThenFailure,
  kStreamPartialThenFailure,
};

bool ClaimCreatesToken(ClaimOutcome outcome) {
  return outcome != ClaimOutcome::kImmediate && outcome != ClaimOutcome::kFailure;
}

bool ClaimPostsInline(ClaimOutcome outcome) {
  return outcome == ClaimOutcome::kPostedFinalThenFailure || outcome == ClaimOutcome::kStreamPartialThenFailure;
}

bool ClaimFails(ClaimOutcome outcome) {
  return outcome != ClaimOutcome::kToken && outcome != ClaimOutcome::kImmediate;
}

struct ClaimRaceState {
  std::mutex mu;
  std::condition_variable cv;
  ClaimOutcome outcome = ClaimOutcome::kToken;
  Workbook* workbook = nullptr;
  bool entered = false;
  bool busy_seen = false;
  bool inline_post_admitted = false;
  std::uint64_t token = 0U;
  std::size_t async_calls = 0U;
  std::size_t cancels = 0U;
};

HostCallOutcome FinishAfterBusyReader(HostCall& call, void* data) {
  auto& state = *static_cast<ClaimRaceState*>(data);
  std::optional<std::uint64_t> token;
  bool inline_post_admitted = false;
  if (ClaimCreatesToken(state.outcome)) {
    auto created = call.create_token();
    if (!created) {
      return HostCallOutcome::kFailed;
    }
    token = created.value();
  }
  if (ClaimPostsInline(state.outcome)) {
    const Value posted = Value::number(42.0);
    const bool is_final = state.outcome == ClaimOutcome::kPostedFinalThenFailure;
    inline_post_admitted = state.workbook->post_host_result_value(*token, &posted, is_final).has_value();
  }
  std::unique_lock<std::mutex> lock(state.mu);
  ++state.async_calls;
  state.inline_post_admitted = inline_post_admitted;
  if (token.has_value()) {
    state.token = *token;
  }
  state.entered = true;
  state.cv.notify_all();
  // Bounded only to turn a broken scheduler/test setup into a failure instead
  // of wedging the concurrency suite indefinitely.
  const bool witnessed = state.cv.wait_for(lock, std::chrono::seconds(30), [&state] { return state.busy_seen; });
  const ClaimOutcome outcome = state.outcome;
  lock.unlock();
  if (!witnessed || ClaimFails(outcome)) {
    call.set_error_message("host callback failed");
    return HostCallOutcome::kFailed;
  }
  if (outcome == ClaimOutcome::kToken) {
    return HostCallOutcome::kOk;
  }
  return call.set_result_value(Value::number(73.0)) ? HostCallOutcome::kOk : HostCallOutcome::kFailed;
}

HostCallOutcome ForwardBusyWitness(HostCall& call, void* data) {
  auto& state = *static_cast<ClaimRaceState*>(data);
  const Value& value = call.arg(0U).values[0];
  const bool busy = value.is_error() && value.as_error() == ErrorCode::Busy;
  if (busy) {
    const std::lock_guard<std::mutex> guard(state.mu);
    state.busy_seen = true;
    state.cv.notify_all();
  }
  const Value result = busy ? Value::error(ErrorCode::Busy) : value;
  return call.set_result_value(result) ? HostCallOutcome::kOk : HostCallOutcome::kFailed;
}

HostFunctionSpec WitnessSpec(ClaimRaceState* state, std::string name = "WITNESS_BUSY") {
  HostFunctionSpec spec;
  spec.name = std::move(name);
  spec.params.push_back(HostParamSpec{"x", std::nullopt, HostParamKind::kValue, false});
  spec.thread_safe = true;
  spec.callback = &ForwardBusyWitness;
  spec.user_data = state;
  return spec;
}

void CountClaimCancel(std::uint64_t, void* data) {
  auto& state = *static_cast<ClaimRaceState*>(data);
  const std::lock_guard<std::mutex> guard(state.mu);
  ++state.cancels;
}

HostFunctionSpec FinishingAsyncSpec(ClaimRaceState* state, ClaimOutcome outcome, std::string name = "FINISH_ON_BUSY") {
  state->outcome = outcome;
  HostFunctionSpec spec;
  spec.name = std::move(name);
  spec.params.push_back(HostParamSpec{"x", std::nullopt, HostParamKind::kValue, false});
  spec.thread_safe = true;
  spec.mode = outcome == ClaimOutcome::kStreamPartialThenFailure ? HostFunctionMode::kStream : HostFunctionMode::kAsync;
  spec.callback = &FinishAfterBusyReader;
  spec.on_cancel = &CountClaimCancel;
  spec.user_data = state;
  return spec;
}

std::size_t ClaimFinishCalls(ClaimRaceState& state) {
  const std::lock_guard<std::mutex> guard(state.mu);
  return state.async_calls;
}

std::size_t ClaimCancels(ClaimRaceState& state) {
  const std::lock_guard<std::mutex> guard(state.mu);
  return state.cancels;
}

bool ClaimInlinePostAdmitted(ClaimRaceState& state) {
  const std::lock_guard<std::mutex> guard(state.mu);
  return state.inline_post_admitted;
}

bool ClaimSawBusyReader(ClaimRaceState& state) {
  const std::lock_guard<std::mutex> guard(state.mu);
  return state.busy_seen;
}

struct ListenerCallCount {
  std::atomic<std::size_t> calls{0U};
};

void CountResultListener(std::uint64_t, void* data) {
  auto& state = *static_cast<ListenerCallCount*>(data);
  state.calls.fetch_add(1U, std::memory_order_relaxed);
}

struct PostGate {
  std::mutex mu;
  std::condition_variable cv;
  bool parked = false;
  bool released = false;
  bool park_timed_out = false;
  bool post_returned = false;
  bool cancel_waited_for_post = false;
  std::uint64_t token = 0U;
  std::uint64_t cancel_token = 0U;
  FormulonErrorCode post_status = FormulonErrorCode::kInternalError;
};

void ParkPost(std::uint64_t token, void* data) {
  auto& gate = *static_cast<PostGate*>(data);
  std::unique_lock<std::mutex> lock(gate.mu);
  gate.token = token;
  gate.parked = true;
  gate.cv.notify_all();
  if (!gate.cv.wait_for(lock, std::chrono::seconds(30), [&gate] { return gate.released; })) {
    gate.park_timed_out = true;
  }
}

void ReleaseParkedPostFromCancel(std::uint64_t token, void* data) {
  auto& gate = *static_cast<PostGate*>(data);
  std::unique_lock<std::mutex> lock(gate.mu);
  gate.cancel_token = token;
  gate.released = true;
  gate.cv.notify_all();
  gate.cancel_waited_for_post =
      gate.cv.wait_for(lock, std::chrono::seconds(30), [&gate] { return gate.post_returned; });
}

struct CloseRaceState {
  PendingAsyncState pending;
  PostGate gate;
};

HostCallOutcome CreateCloseRaceToken(HostCall& call, void* data) {
  auto& state = *static_cast<CloseRaceState*>(data);
  auto token = call.create_token();
  if (!token) {
    return HostCallOutcome::kFailed;
  }
  const std::lock_guard<std::mutex> guard(state.pending.mu);
  ++state.pending.invocations;
  state.pending.tokens.push_back(token.value());
  return HostCallOutcome::kOk;
}

void CancelCloseRaceToken(std::uint64_t token, void* data) {
  auto& state = *static_cast<CloseRaceState*>(data);
  ReleaseParkedPostFromCancel(token, &state.gate);
}

struct InFlightGate {
  std::mutex mu;
  std::condition_variable cv;
  bool entered = false;
  bool released = false;
  std::size_t arrivals = 0U;
  std::uint64_t token = 0U;
};

void ParkInFlightPost(std::uint64_t token, void* data) {
  auto& gate = *static_cast<InFlightGate*>(data);
  std::unique_lock<std::mutex> lock(gate.mu);
  ++gate.arrivals;
  if (gate.arrivals != 1U) {
    return;
  }
  gate.token = token;
  gate.entered = true;
  gate.cv.notify_all();
  gate.cv.wait(lock, [&gate] { return gate.released; });
}

void ReleaseInFlightPost(std::uint64_t, void* data) {
  auto& gate = *static_cast<InFlightGate*>(data);
  const std::lock_guard<std::mutex> guard(gate.mu);
  gate.released = true;
  gate.cv.notify_all();
}

FormulonErrorCode Status(const Expected<void, Error>& result) {
  return result ? FormulonErrorCode::kOk : result.error().code;
}

// The threads each invocation ran on.
struct ThreadLog {
  std::mutex mu;
  std::vector<std::thread::id> threads;
  // Fail every call whose argument is even.
  bool fail_even = false;
};

// Returns the first argument plus one.
HostCallOutcome Increment(HostCall& call, void* data) {
  auto& log = *static_cast<ThreadLog*>(data);
  {
    const std::lock_guard<std::mutex> guard(log.mu);
    log.threads.push_back(std::this_thread::get_id());
  }
  const double n = call.arg(0U).values[0].as_number();
  if (log.fail_even && static_cast<std::uint32_t>(n) % 2U == 0U) {
    call.set_error_message("even argument");
    return HostCallOutcome::kFailed;
  }
  return call.set_result_value(Value::number(n + 1.0)) ? HostCallOutcome::kOk : HostCallOutcome::kFailed;
}

HostFunctionSpec IncrementSpec(std::string name, bool thread_safe, ThreadLog* log) {
  HostFunctionSpec spec;
  spec.name = std::move(name);
  spec.params.push_back(HostParamSpec{"x", std::nullopt, HostParamKind::kValue, false});
  spec.thread_safe = thread_safe;
  spec.callback = &Increment;
  spec.user_data = log;
  return spec;
}

// A thread-safe structured-log sink, installed for its lifetime.
class LockedLogSink {
 public:
  LockedLogSink() {
    set_structured_log_sink(&LockedLogSink::Append, this);
    set_structured_log_min_level(StructuredLogLevel::kDebug);
  }
  ~LockedLogSink() {
    set_structured_log_min_level(StructuredLogLevel::kOff);
    set_structured_log_sink(nullptr);
  }
  LockedLogSink(const LockedLogSink&) = delete;
  LockedLogSink& operator=(const LockedLogSink&) = delete;

  std::size_t count(std::string_view needle) {
    const std::lock_guard<std::mutex> guard(mu_);
    std::size_t n = 0;
    for (const std::string& record : records_) {
      n += record.find(needle) != std::string::npos ? 1U : 0U;
    }
    return n;
  }
  void clear() {
    const std::lock_guard<std::mutex> guard(mu_);
    records_.clear();
  }

 private:
  static void Append(std::string_view record, void* data) {
    auto& sink = *static_cast<LockedLogSink*>(data);
    const std::lock_guard<std::mutex> guard(sink.mu_);
    sink.records_.emplace_back(record);
  }

  std::mutex mu_;
  std::vector<std::string> records_;
};

Value StoredValue(const Workbook& wb, std::uint32_t row, std::uint32_t col) {
  if (const Cell* cell = wb.sheet(0U).cell_at(row, col); cell != nullptr) {
    return cell->cached_value;
  }
  return Value::blank();
}

void RunBusyReaderFinishCase(ClaimOutcome outcome) {
  ClaimRaceState state;
  ListenerCallCount listener;
  Workbook workbook = Workbook::create();
  state.workbook = &workbook;
  workbook.set_calc_mode(CalcMode::kManual);
  ASSERT_TRUE(workbook.add_host_function(FinishingAsyncSpec(&state, outcome)).has_value());
  ASSERT_TRUE(workbook.add_host_function(WitnessSpec(&state, "FORWARD_BUSY_WITNESS")).has_value());
  workbook.set_host_result_listener(&CountResultListener, &listener);
  for (std::uint32_t row = 4U; row <= 5U; ++row) {
    ASSERT_TRUE(workbook.set_cell_formula(0U, row, 3U, "=FORWARD_BUSY_WITNESS(FINISH_ON_BUSY(1))").has_value());
  }

  SchedulerConfig cfg;
  cfg.num_threads = 4U;
  SchedulerStats stats;
  ASSERT_TRUE(workbook.recalc_parallel(default_registry(), cfg, &stats).has_value());
  EXPECT_EQ(ClaimFinishCalls(state), 1U);
  EXPECT_TRUE(ClaimSawBusyReader(state));
  EXPECT_EQ(ClaimInlinePostAdmitted(state), ClaimPostsInline(outcome));
  // The listener sees the inline post only; finish never notifies.
  const std::size_t notifications = listener.calls.load(std::memory_order_relaxed);
  EXPECT_EQ(notifications, ClaimPostsInline(outcome) ? 1U : 0U);
  // A token is cancelled by a callback failure unless a final was already admitted.
  const bool cancels_token =
      ClaimCreatesToken(outcome) && ClaimFails(outcome) && outcome != ClaimOutcome::kPostedFinalThenFailure;
  EXPECT_EQ(ClaimCancels(state), cancels_token ? 1U : 0U);
  EXPECT_EQ(std::as_const(workbook).recalc_engine().dirty().size(), 0U);
  EXPECT_TRUE(workbook.has_dirty_cells());

  const Value first = StoredValue(workbook, 4U, 3U);
  const Value second = StoredValue(workbook, 5U, 3U);
  const bool first_busy = first.is_error() && first.as_error() == ErrorCode::Busy;
  const bool second_busy = second.is_error() && second.as_error() == ErrorCode::Busy;
  ASSERT_NE(first_busy, second_busy);
  const Value& invoking_value = first_busy ? second : first;
  if (ClaimFails(outcome)) {
    ASSERT_TRUE(invoking_value.is_error());
    EXPECT_EQ(invoking_value.as_error(), ErrorCode::Value);
  } else {
    ASSERT_TRUE(invoking_value.is_number());
    EXPECT_DOUBLE_EQ(invoking_value.as_number(), 73.0);
  }

  ASSERT_TRUE(workbook.recalc_parallel(default_registry(), cfg, &stats).has_value());
  EXPECT_EQ(ClaimFinishCalls(state), 1U);
  EXPECT_EQ(listener.calls.load(std::memory_order_relaxed), notifications);
  EXPECT_EQ(ClaimCancels(state), cancels_token ? 1U : 0U);
  if (ClaimFails(outcome)) {
    for (std::uint32_t row = 4U; row <= 5U; ++row) {
      const Value value = StoredValue(workbook, row, 3U);
      ASSERT_TRUE(value.is_error());
      EXPECT_EQ(value.as_error(), ErrorCode::Value);
    }
  } else {
    for (std::uint32_t row = 4U; row <= 5U; ++row) {
      const Value value = StoredValue(workbook, row, 3U);
      ASSERT_TRUE(value.is_number());
      EXPECT_DOUBLE_EQ(value.as_number(), 73.0);
    }
  }
}

// How column B reaches AFFINE; each form evaluates to Ar + 1.
struct AffineForm {
  const char* name;
  const char* prefix;
  const char* suffix;
};

constexpr AffineForm kDirect{"direct", "=AFFINE(", ")"};
constexpr AffineForm kAffineForms[] = {
    kDirect,
    {"defined name", "=AffineOne+", ""},
    {"named lambda value", "=LET(f,AffineFn,f(", "))"},
    {"inline lambda value", "=LET(f,LAMBDA(x,AFFINE(x)),f(", "))"},
};

// Per row r: A = r, B = Ar + 1 through AFFINE in `form`, C =SAFE(Ar), D =Br+Cr.
void Seed(Workbook& wb, ThreadLog* affine, ThreadLog* safe, const AffineForm& form) {
  ASSERT_TRUE(static_cast<bool>(wb.add_host_function(IncrementSpec("AFFINE", false, affine))));
  ASSERT_TRUE(static_cast<bool>(wb.add_host_function(IncrementSpec("SAFE", true, safe))));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("AffineOne", "=AFFINE(0)")));
  ASSERT_TRUE(static_cast<bool>(wb.set_defined_name("AffineFn", "=LAMBDA(x,AFFINE(x))")));
  for (std::uint32_t row = 0U; row < kRows; ++row) {
    const std::string r = std::to_string(row + 1U);
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, row, 0U, Value::number(row))));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row, 1U, std::string(form.prefix) + "A" + r + form.suffix)));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row, 2U, "=SAFE(A" + r + ")")));
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row, 3U, "=B" + r + "+C" + r)));
  }
}

std::size_t CallsOff(ThreadLog& log, std::thread::id caller) {
  const std::lock_guard<std::mutex> guard(log.mu);
  std::size_t n = 0;
  for (const std::thread::id id : log.threads) {
    n += id != caller ? 1U : 0U;
  }
  return n;
}

// Runs the fixture serially and in parallel and compares them.
void RunAndCompare(bool fail_even, const AffineForm& form) {
  ThreadLog serial_affine;
  ThreadLog serial_safe;
  ThreadLog affine;
  ThreadLog safe;
  serial_safe.fail_even = fail_even;
  safe.fail_even = fail_even;
  Workbook serial = Workbook::create();
  Workbook parallel = Workbook::create();
  ASSERT_NO_FATAL_FAILURE(Seed(serial, &serial_affine, &serial_safe, form));
  ASSERT_NO_FATAL_FAILURE(Seed(parallel, &affine, &safe, form));

  SchedulerConfig cfg;
  cfg.num_threads = 4U;
  SchedulerStats stats;
  ASSERT_TRUE(static_cast<bool>(serial.recalc(default_registry())));
  ASSERT_TRUE(static_cast<bool>(parallel.recalc_parallel(default_registry(), cfg, &stats)));
  EXPECT_GE(stats.parallel_steps, 1U);
  EXPECT_GE(stats.worker_threads_started, 2U);

  const std::thread::id caller = std::this_thread::get_id();
  EXPECT_EQ(affine.threads.size(), kRows);
  EXPECT_EQ(safe.threads.size(), kRows);
  EXPECT_EQ(CallsOff(affine, caller), 0U);
  EXPECT_GT(CallsOff(safe, caller), 0U);

  for (std::uint32_t row = 0U; row < kRows; ++row) {
    for (std::uint32_t col = 1U; col <= 3U; ++col) {
      EXPECT_EQ(StoredValue(serial, row, col), StoredValue(parallel, row, col))
          << "value mismatch at (" << row << ", " << col << ")";
    }
    const Value b = StoredValue(parallel, row, 1U);
    ASSERT_TRUE(b.is_number()) << "B row " << row;
    EXPECT_EQ(b.as_number(), row + 1.0) << "B row " << row;
  }
}

TEST(HostFunctionParallel, ThreadAffineFunctionsStayOnTheCallingThread) {
  for (const AffineForm& form : kAffineForms) {
    SCOPED_TRACE(form.name);
    RunAndCompare(/*fail_even=*/false, form);
  }
}

TEST(HostFunctionParallel, FailureLogFromWorkersWithASink) {
  LockedLogSink sink;
  RunAndCompare(/*fail_even=*/true, kDirect);
  // Serial and parallel: one first-failure line and one count line each.
  EXPECT_EQ(sink.count("\"event\":\"eval.host_function.failed\""), 2U);
  EXPECT_EQ(sink.count("\"event\":\"eval.host_function.more_failures\""), 2U);
  EXPECT_EQ(sink.count("\"count\":" + std::to_string(kRows / 2U - 1U)), 2U);
}

TEST(HostFunctionParallel, ThreadSafeAsyncSameKeyCallsOnce) {
  PendingAsyncState state;
  Workbook workbook = Workbook::create();
  workbook.set_calc_mode(CalcMode::kManual);
  ASSERT_TRUE(workbook.add_host_function(PendingAsyncSpec("PARALLEL_ASYNC", &state, true)).has_value());
  for (std::uint32_t row = 0U; row < kRows; ++row) {
    ASSERT_TRUE(workbook.set_cell_formula(0U, row, 3U, "=PARALLEL_ASYNC(1)").has_value());
  }

  SchedulerConfig cfg;
  cfg.num_threads = 4U;
  SchedulerStats stats;
  ASSERT_TRUE(workbook.recalc_parallel(default_registry(), cfg, &stats).has_value());
  EXPECT_EQ(InvocationCount(state), 1U);
  const std::uint64_t token = OnlyToken(state);
  ASSERT_NE(token, 0U);
  for (std::uint32_t row = 0U; row < kRows; ++row) {
    const Value value = StoredValue(workbook, row, 3U);
    ASSERT_TRUE(value.is_error()) << "row " << row;
    EXPECT_EQ(value.as_error(), ErrorCode::Busy) << "row " << row;
  }

  const Value final_value = Value::number(42.0);
  ASSERT_EQ(Status(workbook.post_host_result_value(token, &final_value, true)), FormulonErrorCode::kOk);
  ASSERT_TRUE(workbook.recalc_parallel(default_registry(), cfg, &stats).has_value());
  EXPECT_FALSE(workbook.has_pending_host_calls());
  for (std::uint32_t row = 0U; row < kRows; ++row) {
    const Value value = StoredValue(workbook, row, 3U);
    ASSERT_TRUE(value.is_number()) << "row " << row;
    EXPECT_DOUBLE_EQ(value.as_number(), 42.0) << "row " << row;
  }
}

TEST(HostFunctionParallel, PendingPostRefusedByCloseIsCoveredByCancel) {
  CloseRaceState state;
  auto workbook = std::make_unique<Workbook>(Workbook::create());
  workbook->set_calc_mode(CalcMode::kManual);
  HostFunctionSpec spec;
  spec.name = "CLOSE_RACE";
  spec.params.push_back(HostParamSpec{"x", std::nullopt, HostParamKind::kValue, false});
  spec.mode = HostFunctionMode::kAsync;
  spec.callback = &CreateCloseRaceToken;
  spec.on_cancel = &CancelCloseRaceToken;
  spec.user_data = &state;
  ASSERT_TRUE(workbook->add_host_function(std::move(spec)).has_value());
  ASSERT_TRUE(workbook->set_cell_formula(0U, 4U, 3U, "=CLOSE_RACE(1)").has_value());
  ASSERT_TRUE(workbook->recalc(default_registry()).has_value());
  const std::uint64_t token = OnlyToken(state.pending);
  ASSERT_NE(token, 0U);

  Workbook* const raw_workbook = workbook.get();
  raw_workbook->host_tokens().set_pre_admission_hook_for_testing(&ParkPost, &state.gate);
  const Value final_value = Value::number(17.0);
  std::thread posting([&] {
    const FormulonErrorCode status = Status(raw_workbook->post_host_result_value(token, &final_value, true));
    const std::lock_guard<std::mutex> guard(state.gate.mu);
    state.gate.post_status = status;
    state.gate.post_returned = true;
    state.gate.cv.notify_all();
  });
  bool parked = false;
  {
    std::unique_lock<std::mutex> lock(state.gate.mu);
    parked = state.gate.cv.wait_for(lock, std::chrono::seconds(30), [&state] { return state.gate.parked; });
  }
  if (!parked) {
    {
      const std::lock_guard<std::mutex> guard(state.gate.mu);
      state.gate.released = true;
    }
    state.gate.cv.notify_all();
    posting.join();
    FAIL() << "post did not reach the pre-admission hook";
  }

  std::mutex destroy_mu;
  std::condition_variable destroy_cv;
  bool destroyed = false;
  std::thread destroying([&] {
    workbook.reset();
    {
      const std::lock_guard<std::mutex> guard(destroy_mu);
      destroyed = true;
    }
    destroy_cv.notify_all();
  });
  posting.join();
  destroying.join();
  EXPECT_TRUE(destroyed);
  EXPECT_EQ(state.gate.post_status, FormulonErrorCode::kNotFound);
  EXPECT_EQ(state.gate.cancel_token, token);
  EXPECT_FALSE(state.gate.park_timed_out);
  EXPECT_TRUE(state.gate.cancel_waited_for_post);
}

TEST(HostFunctionParallel, TwoFinalsRaceOneAdmitted) {
  PendingAsyncState state;
  Workbook workbook = Workbook::create();
  workbook.set_calc_mode(CalcMode::kManual);
  ASSERT_TRUE(workbook.add_host_function(PendingAsyncSpec("RACING_ASYNC", &state, false)).has_value());
  ASSERT_TRUE(workbook.set_cell_formula(0U, 4U, 3U, "=RACING_ASYNC(1)").has_value());
  ASSERT_TRUE(workbook.recalc(default_registry()).has_value());
  const std::uint64_t token = OnlyToken(state);
  ASSERT_NE(token, 0U);

  std::mutex start_mu;
  std::condition_variable start_cv;
  std::size_t ready = 0U;
  bool start = false;
  FormulonErrorCode first_status = FormulonErrorCode::kInternalError;
  FormulonErrorCode second_status = FormulonErrorCode::kInternalError;
  const Value first_value = Value::number(101.0);
  const Value second_value = Value::number(202.0);
  const auto post_after_start = [&](const Value& value, FormulonErrorCode* status) {
    {
      std::unique_lock<std::mutex> lock(start_mu);
      ++ready;
      start_cv.notify_all();
      start_cv.wait(lock, [&start] { return start; });
    }
    *status = Status(workbook.post_host_result_value(token, &value, true));
  };
  std::thread first(post_after_start, std::cref(first_value), &first_status);
  std::thread second(post_after_start, std::cref(second_value), &second_status);
  {
    std::unique_lock<std::mutex> lock(start_mu);
    start_cv.wait(lock, [&ready] { return ready == 2U; });
    start = true;
  }
  start_cv.notify_all();
  first.join();
  second.join();

  EXPECT_TRUE((first_status == FormulonErrorCode::kOk && second_status == FormulonErrorCode::kNotFound) ||
              (second_status == FormulonErrorCode::kOk && first_status == FormulonErrorCode::kNotFound));
  ASSERT_TRUE(workbook.recalc(default_registry()).has_value());
  const Value cached = StoredValue(workbook, 4U, 3U);
  ASSERT_TRUE(cached.is_number());
  EXPECT_TRUE(cached.as_number() == 101.0 || cached.as_number() == 202.0);
}

TEST(HostFunctionParallel, DestroyWaitsForInflightPost) {
  PendingAsyncState state;
  std::atomic<bool> close_started{false};
  auto workbook = std::make_unique<Workbook>(Workbook::create());
  workbook->set_calc_mode(CalcMode::kManual);
  ASSERT_TRUE(workbook->add_host_function(PendingAsyncSpec("DESTROY_RACE", &state, false, HostFunctionMode::kStream))
                  .has_value());
  ASSERT_TRUE(workbook->set_cell_formula(0U, 4U, 3U, "=DESTROY_RACE(1)").has_value());
  ASSERT_TRUE(workbook->recalc(default_registry()).has_value());
  const std::uint64_t token = OnlyToken(state);
  ASSERT_NE(token, 0U);

  InFlightGate gate;
  Workbook* const raw_workbook = workbook.get();
  raw_workbook->host_tokens().set_in_flight_hook_for_testing(&ParkInFlightPost, &gate);
  raw_workbook->host_tokens().set_close_observer_for_testing(&close_started);
  const Value partial = Value::number(23.0);
  FormulonErrorCode post_status = FormulonErrorCode::kInternalError;
  std::thread posting([&] { post_status = Status(raw_workbook->post_host_result_value(token, &partial, false)); });
  bool hook_entered = false;
  {
    std::unique_lock<std::mutex> lock(gate.mu);
    hook_entered = gate.cv.wait_for(lock, std::chrono::seconds(30), [&gate] { return gate.entered; });
  }
  if (!hook_entered) {
    {
      const std::lock_guard<std::mutex> guard(gate.mu);
      gate.released = true;
    }
    gate.cv.notify_all();
    posting.join();
    FAIL() << "post did not reach the in-flight hook";
  }

  std::mutex destroy_mu;
  std::condition_variable destroy_cv;
  bool destroyed = false;
  std::thread destroying([&] {
    workbook.reset();
    {
      const std::lock_guard<std::mutex> guard(destroy_mu);
      destroyed = true;
    }
    destroy_cv.notify_all();
  });
  const auto close_deadline = std::chrono::steady_clock::now() + std::chrono::seconds(30);
  while (!close_started.load(std::memory_order_acquire) && std::chrono::steady_clock::now() < close_deadline) {
    std::this_thread::yield();
  }
  const bool started = close_started.load(std::memory_order_acquire);
  EXPECT_TRUE(started);
  {
    std::unique_lock<std::mutex> lock(destroy_mu);
    EXPECT_FALSE(destroy_cv.wait_for(lock, std::chrono::milliseconds(100), [&destroyed] { return destroyed; }));
  }
  ReleaseInFlightPost(token, &gate);
  posting.join();
  destroying.join();
  EXPECT_EQ(post_status, FormulonErrorCode::kOk);
  EXPECT_TRUE(destroyed);
}

TEST(HostFunctionParallel, TouchDuringInvokingSeesBusyNoRemap) {
  ClaimRaceState state;
  Workbook workbook = Workbook::create();
  workbook.set_calc_mode(CalcMode::kManual);
  ASSERT_TRUE(
      workbook.add_host_function(FinishingAsyncSpec(&state, ClaimOutcome::kToken, "WAITING_ASYNC")).has_value());
  ASSERT_TRUE(workbook.add_host_function(WitnessSpec(&state)).has_value());
  for (std::uint32_t row = 4U; row <= 5U; ++row) {
    ASSERT_TRUE(workbook.set_cell_formula(0U, row, 3U, "=WITNESS_BUSY(WAITING_ASYNC(1))").has_value());
  }

  SchedulerConfig cfg;
  cfg.num_threads = 4U;
  SchedulerStats stats;
  ASSERT_TRUE(workbook.recalc_parallel(default_registry(), cfg, &stats).has_value());
  {
    const std::lock_guard<std::mutex> guard(state.mu);
    EXPECT_TRUE(state.entered);
    EXPECT_TRUE(state.busy_seen);
    EXPECT_EQ(state.async_calls, 1U);
    EXPECT_NE(state.token, 0U);
  }
  for (std::uint32_t row = 4U; row <= 5U; ++row) {
    const Value value = StoredValue(workbook, row, 3U);
    ASSERT_TRUE(value.is_error()) << "row " << row;
    EXPECT_EQ(value.as_error(), ErrorCode::Busy) << "row " << row;
  }
}

TEST(HostFunctionParallel, ImmediateResultWakesBusyReaderOnNextRecalc) {
  RunBusyReaderFinishCase(ClaimOutcome::kImmediate);
}

TEST(HostFunctionParallel, CallbackFailureWakesBusyReaderOnNextRecalc) {
  RunBusyReaderFinishCase(ClaimOutcome::kFailure);
}

TEST(HostFunctionParallel, FailureAfterTokenCancelsAndWakesBusyReader) {
  RunBusyReaderFinishCase(ClaimOutcome::kTokenThenFailure);
}

TEST(HostFunctionParallel, FailureAfterInlineFinalDiscardsItAndWakesBusyReader) {
  RunBusyReaderFinishCase(ClaimOutcome::kPostedFinalThenFailure);
}

TEST(HostFunctionParallel, FailureAfterInlineStreamPartialCancelsAndWakesBusyReader) {
  RunBusyReaderFinishCase(ClaimOutcome::kStreamPartialThenFailure);
}

struct ListenerSwapState {
  std::mutex mu;
  std::condition_variable cv;
  bool old_entered = false;
  bool release_old = false;
  bool new_entered = false;
  bool swap_started = false;
  std::size_t old_calls = 0U;
  std::size_t new_calls = 0U;
  std::atomic<bool> swap_returned{false};
};

void BlockingOldListener(std::uint64_t, void* data) {
  auto& state = *static_cast<ListenerSwapState*>(data);
  std::unique_lock<std::mutex> lock(state.mu);
  ++state.old_calls;
  if (state.old_calls == 1U) {
    state.old_entered = true;
    state.cv.notify_all();
    state.cv.wait(lock, [&state] { return state.release_old; });
  }
}

void NewListener(std::uint64_t, void* data) {
  auto& state = *static_cast<ListenerSwapState*>(data);
  const std::lock_guard<std::mutex> guard(state.mu);
  ++state.new_calls;
  state.new_entered = true;
  state.cv.notify_all();
}

TEST(HostFunctionParallel, ListenerCrossSwapWaits) {
  PendingAsyncState first_state;
  PendingAsyncState second_state;
  ListenerSwapState listener_state;
  Workbook workbook = Workbook::create();
  workbook.set_calc_mode(CalcMode::kManual);
  ASSERT_TRUE(workbook.add_host_function(PendingAsyncSpec("STREAM_ONE", &first_state, false, HostFunctionMode::kStream))
                  .has_value());
  ASSERT_TRUE(
      workbook.add_host_function(PendingAsyncSpec("STREAM_TWO", &second_state, false, HostFunctionMode::kStream))
          .has_value());
  ASSERT_TRUE(workbook.set_cell_formula(0U, 4U, 3U, "=STREAM_ONE(1)").has_value());
  ASSERT_TRUE(workbook.set_cell_formula(0U, 5U, 3U, "=STREAM_TWO(2)").has_value());
  ASSERT_TRUE(workbook.recalc(default_registry()).has_value());
  const std::uint64_t first_token = OnlyToken(first_state);
  const std::uint64_t second_token = OnlyToken(second_state);
  ASSERT_NE(first_token, 0U);
  ASSERT_NE(second_token, 0U);
  workbook.set_host_result_listener(&BlockingOldListener, &listener_state);

  const Value partial = Value::number(42.0);
  FormulonErrorCode first_status = FormulonErrorCode::kInternalError;
  std::thread posting([&] { first_status = Status(workbook.post_host_result_value(first_token, &partial, false)); });
  bool old_entered = false;
  {
    std::unique_lock<std::mutex> lock(listener_state.mu);
    old_entered = listener_state.cv.wait_for(lock, std::chrono::seconds(30),
                                             [&listener_state] { return listener_state.old_entered; });
  }
  if (!old_entered) {
    posting.join();
    FAIL() << "post did not enter the original listener";
  }

  std::thread swapping([&] {
    {
      const std::lock_guard<std::mutex> guard(listener_state.mu);
      listener_state.swap_started = true;
    }
    listener_state.cv.notify_all();
    workbook.set_host_result_listener(&NewListener, &listener_state);
    listener_state.swap_returned.store(true, std::memory_order_release);
    listener_state.cv.notify_all();
  });
  FormulonErrorCode second_status = FormulonErrorCode::kInternalError;
  std::thread second_post([&] {
    const auto deadline = std::chrono::steady_clock::now() + std::chrono::seconds(30);
    do {
      second_status = Status(workbook.post_host_result_value(second_token, &partial, false));
      if (second_status != FormulonErrorCode::kOk) {
        return;
      }
      bool new_entered = false;
      {
        const std::lock_guard<std::mutex> guard(listener_state.mu);
        new_entered = listener_state.new_entered;
      }
      if (new_entered) {
        return;
      }
      std::this_thread::yield();
    } while (std::chrono::steady_clock::now() < deadline);
  });
  {
    std::unique_lock<std::mutex> lock(listener_state.mu);
    listener_state.cv.wait(lock, [&listener_state] { return listener_state.swap_started; });
  }
  second_post.join();
  EXPECT_EQ(second_status, FormulonErrorCode::kOk);
  {
    std::unique_lock<std::mutex> lock(listener_state.mu);
    EXPECT_TRUE(listener_state.new_entered);
    // The second generation can be called only after installation. Keep the
    // first generation in flight while observing that the external swap has
    // not returned.
    EXPECT_FALSE(listener_state.cv.wait_for(lock, std::chrono::milliseconds(100), [&listener_state] {
      return listener_state.swap_returned.load(std::memory_order_acquire);
    }));
    listener_state.release_old = true;
  }
  listener_state.cv.notify_all();
  posting.join();
  swapping.join();
  EXPECT_EQ(first_status, FormulonErrorCode::kOk);
  EXPECT_TRUE(listener_state.swap_returned.load(std::memory_order_acquire));
  EXPECT_GE(listener_state.old_calls, 1U);
  EXPECT_EQ(listener_state.new_calls, 1U);
}

}  // namespace
}  // namespace formulon::eval
