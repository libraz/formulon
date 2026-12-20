// Pooled recalc workers read every sheet under the caller's hold, without the
// sheet lock, while a second thread posts host results and polls for pending
// host calls as the threading contract allows. The layers cover range reads
// over standing spills, phantom and anchor reads, error details, a legacy
// array block, a refused spill and a thread-safe host function; every round
// must match the serial engine.

#include <algorithm>
#include <atomic>
#include <cstdint>
#include <mutex>
#include <optional>
#include <string>
#include <thread>
#include <vector>

#include "eval/function_registry.h"
#include "eval/host_call.h"
#include "eval/host_functions.h"
#include "eval/recalc_engine.h"
#include "eval/scheduler.h"
#include "gtest/gtest.h"
#include "sheet.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace {

// Rows per column: enough pooled tasks per worker, small enough for the TSan event budget.
constexpr std::uint32_t kRows = 48U;
// The async column, left out of the comparison: its value follows the posts.
constexpr std::uint32_t kAsyncCol = 12U;

eval::HostCallOutcome Echo(eval::HostCall& call, void* /*data*/) {
  return call.set_result_value(call.arg(0U).values[0]) ? eval::HostCallOutcome::kOk : eval::HostCallOutcome::kFailed;
}

struct PendingTokens {
  std::mutex mu;
  std::vector<std::uint64_t> tokens;
};

eval::HostCallOutcome CreateToken(eval::HostCall& call, void* data) {
  auto token = call.create_token();
  if (!token) {
    return eval::HostCallOutcome::kFailed;
  }
  auto& pending = *static_cast<PendingTokens*>(data);
  const std::lock_guard<std::mutex> guard(pending.mu);
  pending.tokens.push_back(token.value());
  return eval::HostCallOutcome::kOk;
}

void IgnoreCancel(std::uint64_t, void*) {}

std::string Col(std::uint32_t c) {
  return std::string(1, static_cast<char>('A' + c));
}

void Formula(Workbook& wb, std::size_t sheet, std::uint32_t row, std::uint32_t col, const std::string& text) {
  ASSERT_TRUE(wb.set_cell_formula(sheet, row, col, text).has_value()) << text;
}

Workbook Build(PendingTokens* pending) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");
  eval::HostFunctionSpec echo;
  echo.name = "ECHO";
  echo.params.push_back(eval::HostParamSpec{"x", std::nullopt, eval::HostParamKind::kValue, false});
  echo.thread_safe = true;
  echo.callback = &Echo;
  EXPECT_TRUE(wb.add_host_function(echo).has_value());
  eval::HostFunctionSpec stream;
  stream.name = "FEED";
  stream.params.push_back(eval::HostParamSpec{"x", std::nullopt, eval::HostParamKind::kValue, false});
  stream.thread_safe = true;
  stream.mode = eval::HostFunctionMode::kStream;
  stream.callback = &CreateToken;
  stream.on_cancel = &IgnoreCancel;
  stream.user_data = pending;
  EXPECT_TRUE(wb.add_host_function(stream).has_value());

  // Inputs: Z1 drives every layer; standing spills, a legacy array block and an error on both sheets.
  Formula(wb, 0U, 0U, 25U, "=2");
  Formula(wb, 1U, 0U, 25U, "=Sheet1!Z1+1");
  Formula(wb, 0U, 0U, 0U, "=SEQUENCE(" + std::to_string(kRows) + ",1,Z1)");
  Formula(wb, 1U, 0U, 0U, "=SEQUENCE(" + std::to_string(kRows) + ",1,Z1)");
  EXPECT_TRUE(wb.set_array_formula(0U, 0U, 1U, kRows, 1U, "=ROW(B1:B" + std::to_string(kRows) + ")*Z1").has_value());
  Formula(wb, 0U, 0U, 26U, "=SEQUENCE(-Z1)");
  // A refused spill in the pool: AB2 sits in AB1's footprint.
  Formula(wb, 0U, 1U, 27U, "=1");
  Formula(wb, 0U, 0U, 27U, "=SEQUENCE(Z1+1)");

  for (std::uint32_t r = 0; r < kRows; ++r) {
    const std::string row = std::to_string(r + 1U);
    Formula(wb, 0U, r, 2U, "=SUM(A:A)+Sheet2!A" + row);
    Formula(wb, 0U, r, 3U, "=A" + row + "*2+B" + row);
    Formula(wb, 0U, r, 4U, "=INDEX(A1#," + row + ")+INDEX(Sheet2!A1#," + row + ")");
    Formula(wb, 0U, r, 5U, "=IFERROR(AA1,-1)+ISERROR(AB1)");
    Formula(wb, 0U, r, 6U, "=ECHO(A" + row + ")+ECHO(Sheet2!A" + row + ")");
    Formula(wb, 0U, r, 7U, "=SEQUENCE(1,2,C" + row + ")");
    Formula(wb, 0U, r, 9U, "=SUMPRODUCT(B1:B" + row + ",Sheet2!A1:A" + row + ")");
    Formula(wb, 0U, r, 10U, "=COUNT(H1:I" + row + ")+D" + row);
    Formula(wb, 1U, r, 2U, "=Sheet1!C" + row + "-Sheet1!E" + row);
    Formula(wb, 0U, r, 11U, "=Sheet2!C" + row + "+K" + row);
  }
  Formula(wb, 0U, 0U, kAsyncCol, "=FEED(Z1)");
  return wb;
}

std::vector<std::string> Snapshot(const Workbook& wb) {
  std::vector<std::string> out;
  for (std::size_t s = 0; s < wb.sheet_count(); ++s) {
    const Sheet& sheet = wb.sheet(s);
    for (std::uint32_t r = 0; r < kRows + 2U; ++r) {
      for (std::uint32_t c = 0; c < 28U; ++c) {
        if (s == 0U && c == kAsyncCol) {
          continue;
        }
        const Value v = sheet.resolve_cell_value(r, c);
        std::string cell = std::to_string(s) + ":" + Col(c % 26U) + std::to_string(c / 26U) + std::to_string(r) + "=";
        if (v.is_number()) {
          cell += std::to_string(v.as_number());
        } else if (v.is_error()) {
          cell += "#" + std::to_string(static_cast<int>(v.as_error()));
        } else {
          cell += std::to_string(static_cast<int>(v.kind()));
        }
        out.push_back(cell);
      }
    }
    for (const SpillFootprint& f : sheet.committed_spill_footprints()) {
      out.push_back("spill " + std::to_string(s) + ":" + std::to_string(f.anchor_row) + "," +
                    std::to_string(f.anchor_col) + " " + std::to_string(f.rows) + "x" + std::to_string(f.cols));
    }
    for (const BlockedSpillFootprint& b : sheet.blocked_spill_footprints()) {
      out.push_back("blocked " + std::to_string(s) + ":" + std::to_string(b.anchor_row) + "," +
                    std::to_string(b.anchor_col));
    }
    out.push_back("details " + std::to_string(sheet.error_details().size()));
  }
  std::sort(out.begin(), out.end());
  return out;
}

TEST(SheetLayerLock, PooledLayersReadHeldSheetsWhileHostPostsArrive) {
  constexpr int kRounds = 6;
  std::vector<std::vector<std::string>> want;
  {
    PendingTokens pending;
    Workbook serial = Build(&pending);
    for (int round = 0; round < kRounds; ++round) {
      Formula(serial, 0U, 0U, 25U, "=" + std::to_string(round + 2));
      ASSERT_TRUE(serial.recalc(eval::default_registry()).has_value());
      want.push_back(Snapshot(serial));
    }
  }

  for (const std::uint32_t threads : {4U, 8U}) {
    PendingTokens pending;
    Workbook wb = Build(&pending);
    std::atomic<bool> stop{false};
    std::thread poster([&] {
      double n = 0.0;
      while (!stop.load(std::memory_order_acquire)) {
        std::vector<std::uint64_t> tokens;
        {
          const std::lock_guard<std::mutex> guard(pending.mu);
          tokens = pending.tokens;
        }
        for (const std::uint64_t token : tokens) {
          const Value partial = Value::number(n);
          (void)wb.post_host_result_value(token, &partial, /*is_final=*/false);
        }
        (void)wb.has_pending_host_calls();
        n += 1.0;
        std::this_thread::yield();
      }
    });
    eval::SchedulerConfig cfg;
    cfg.num_threads = threads;
    for (int round = 0; round < kRounds; ++round) {
      Formula(wb, 0U, 0U, 25U, "=" + std::to_string(round + 2));
      // EXPECT, not ASSERT: the poster thread must be joined.
      EXPECT_TRUE(wb.recalc_parallel(eval::default_registry(), cfg, nullptr).has_value());
      EXPECT_EQ(Snapshot(wb), want[static_cast<std::size_t>(round)]) << "threads=" << threads << " round=" << round;
    }
    stop.store(true, std::memory_order_release);
    poster.join();
  }
}

}  // namespace
}  // namespace formulon
