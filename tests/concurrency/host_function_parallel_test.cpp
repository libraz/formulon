//
// Host-registered functions under the parallel scheduler. A function that is
// not thread-safe runs on the calling thread only, however a formula reaches
// it (directly, through a defined name or a lambda), a thread-safe one may run
// on the workers, and the result equals the serial pass. The failure log is
// written from the workers too, so a run with a log sink is repeated.

#include <cstddef>
#include <cstdint>
#include <mutex>
#include <optional>
#include <string>
#include <string_view>
#include <thread>
#include <utility>
#include <vector>

#include "cell.h"
#include "eval/function_registry.h"
#include "eval/host_call.h"
#include "eval/host_functions.h"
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

}  // namespace
}  // namespace formulon::eval
