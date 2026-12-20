// Spill anchors claiming the same cells resolve the same way under the
// parallel scheduler as under the serial engine: whichever anchor is volatile,
// whichever comes first in address order, whether the two share a layer, and
// whether a standing spill shrinks, grows or sits in a cycle. The serial walk
// takes anchors in ascending order with every anchor not yet reached still
// holding its previous region, so a standing spill blocks an earlier anchor
// that collides with it, and a region released earlier in the walk is free for
// a later anchor.

#include <algorithm>
#include <atomic>
#include <cstdint>
#include <optional>
#include <string>
#include <utility>
#include <vector>

#include "calc_settings.h"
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

// One formula entry: sheet index, A1 address, formula text.
struct Entry {
  std::size_t sheet;
  const char* address;
  std::string formula;
};

struct CollisionCase {
  const char* name;
  std::size_t sheets;
  // Entered in order, with a recalc after each.
  std::vector<Entry> setup;
  // Entered after the setup with no recalc, so the compared recalc is the one that sees them.
  std::vector<Entry> edit;
  bool iterative = false;
};

constexpr std::uint32_t kRows = 8;
constexpr std::uint32_t kCols = 8;

std::pair<std::uint32_t, std::uint32_t> ParseA1(const char* a1) {
  std::uint32_t col = 0;
  const char* p = a1;
  while (*p >= 'A' && *p <= 'Z') {
    col = col * 26U + static_cast<std::uint32_t>(*p - 'A' + 1);
    ++p;
  }
  std::uint32_t row = 0;
  while (*p >= '0' && *p <= '9') {
    row = row * 10U + static_cast<std::uint32_t>(*p - '0');
    ++p;
  }
  return {row - 1U, col - 1U};
}

std::string Where(std::size_t sheet, std::uint32_t r, std::uint32_t c) {
  return "S" + std::to_string(sheet) + "R" + std::to_string(r) + "C" + std::to_string(c);
}

std::string DetailText(const CellErrorDetail& d) {
  return std::to_string(static_cast<int>(d.code)) + "/" + std::to_string(static_cast<int>(d.shape)) + "/" +
         std::to_string(d.sub_type) + "/" + std::to_string(d.iftab) + "/" + std::to_string(d.ptg) + "/" +
         std::to_string(static_cast<int>(d.binop));
}

// Values of the top-left block of every sheet, every spill region, every
// refused footprint with its cause, and every saved error detail.
std::vector<std::string> Snapshot(const Workbook& wb) {
  std::vector<std::string> out;
  for (std::size_t s = 0; s < wb.sheet_count(); ++s) {
    const Sheet& sheet = wb.sheet(s);
    for (std::uint32_t r = 0; r < kRows; ++r) {
      for (std::uint32_t c = 0; c < kCols; ++c) {
        const Value v = sheet.resolve_cell_value(r, c);
        std::string cell = Where(s, r, c) + "=";
        switch (v.kind()) {
          case ValueKind::Number:
            cell += std::to_string(v.as_number());
            break;
          case ValueKind::Error:
            cell += "#" + std::to_string(static_cast<int>(v.as_error()));
            break;
          case ValueKind::Blank:
            cell += "_";
            break;
          default:
            cell += "?";
            break;
        }
        out.push_back(cell);
      }
    }
    for (const SpillFootprint& f : sheet.committed_spill_footprints()) {
      out.push_back("spill " + Where(s, f.anchor_row, f.anchor_col) + " " + std::to_string(f.rows) + "x" +
                    std::to_string(f.cols));
    }
    for (const BlockedSpillFootprint& b : sheet.blocked_spill_footprints()) {
      out.push_back("blocked " + Where(s, b.anchor_row, b.anchor_col) + " " + std::to_string(b.rows) + "x" +
                    std::to_string(b.cols) + " cause " + std::to_string(static_cast<int>(b.cause)));
    }
    for (const auto& [a, d] : sheet.error_details()) {
      out.push_back("detail " + Where(s, a.row, a.col) + " " + DetailText(d));
    }
    for (const auto& [a, d] : sheet.spill_element_details()) {
      out.push_back("element detail " + Where(s, a.row, a.col) + " " + DetailText(d));
    }
  }
  std::sort(out.begin(), out.end());
  return out;
}

void Enter(Workbook& wb, const Entry& e) {
  const auto [row, col] = ParseA1(e.address);
  EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(e.sheet, row, col, e.formula))) << e.address;
}

Workbook Build(const CollisionCase& c) {
  Workbook wb = Workbook::create();
  for (std::size_t s = 1; s < c.sheets; ++s) {
    wb.add_sheet("Sheet" + std::to_string(s + 1U));
  }
  if (c.iterative) {
    IterativeOptions opts;
    opts.enabled = true;
    wb.set_iterative_options(opts);
  }
  for (const Entry& e : c.setup) {
    Enter(wb, e);
    EXPECT_TRUE(static_cast<bool>(wb.recalc_full(eval::default_registry())));
  }
  for (const Entry& e : c.edit) {
    Enter(wb, e);
  }
  return wb;
}

// E1 spills down E1:E3 and D3 spills across D3:F3; they meet at E3. Z1 drives both.
const CollisionCase kCases[] = {
    {"SameLayerRowStanding", 1, {{0, "Z1", "=3"}, {0, "D3", "=SEQUENCE(1,3)"}, {0, "E1", "=SEQUENCE(3)"}}, {}},
    {"SameLayerColumnStanding", 1, {{0, "Z1", "=3"}, {0, "E1", "=SEQUENCE(3)"}, {0, "D3", "=SEQUENCE(1,3)"}}, {}},
    {"VolatileColumnRowStanding",
     1,
     {{0, "Z1", "=3"}, {0, "D3", "=SEQUENCE(1,3)"}, {0, "E1", "=SEQUENCE(3)+0*RAND()"}},
     {}},
    {"VolatileColumnColumnStanding",
     1,
     {{0, "Z1", "=3"}, {0, "E1", "=SEQUENCE(3)+0*RAND()"}, {0, "D3", "=SEQUENCE(1,3)"}},
     {}},
    {"VolatileRowRowStanding",
     1,
     {{0, "Z1", "=3"}, {0, "D3", "=SEQUENCE(1,3)+0*RAND()"}, {0, "E1", "=SEQUENCE(3)"}},
     {}},
    {"VolatileRowColumnStanding",
     1,
     {{0, "Z1", "=3"}, {0, "E1", "=SEQUENCE(3)"}, {0, "D3", "=SEQUENCE(1,3)+0*RAND()"}},
     {}},
    {"LaterLayerColumnRowStanding", 1, {{0, "Z1", "=3"}, {0, "D3", "=SEQUENCE(1,3)"}, {0, "E1", "=SEQUENCE(Z1)"}}, {}},
    {"LaterLayerColumnColumnStanding",
     1,
     {{0, "Z1", "=3"}, {0, "E1", "=SEQUENCE(Z1)"}, {0, "D3", "=SEQUENCE(1,3)"}},
     {}},
    {"LaterLayerRowRowStanding", 1, {{0, "Z1", "=3"}, {0, "D3", "=SEQUENCE(1,Z1)"}, {0, "E1", "=SEQUENCE(3)"}}, {}},
    {"LaterLayerRowColumnStanding", 1, {{0, "Z1", "=3"}, {0, "E1", "=SEQUENCE(3)"}, {0, "D3", "=SEQUENCE(1,Z1)"}}, {}},
    // The earlier anchor gives its region up; the later one, blocked by it, takes the freed cell in the same pass.
    {"ShrinkReleaseEarlierReleaser",
     1,
     {{0, "Z1", "=3"}, {0, "E1", "=IF(Z1=1,0,SEQUENCE(3))"}, {0, "D3", "=SEQUENCE(1,3)+Z1*0"}},
     {{0, "Z1", "=1"}}},
    // The later anchor gives its region up after the earlier one, blocked by it, was refused again.
    {"ShrinkReleaseLaterReleaser",
     1,
     {{0, "Z1", "=3"}, {0, "D3", "=IF(Z1=1,0,SEQUENCE(1,3))"}, {0, "E1", "=SEQUENCE(3)+Z1*0"}},
     {{0, "Z1", "=1"}}},
    // A standing spill grows into a later anchor's region, which still stands when it is reached.
    {"GrowEarlierIntoLater",
     1,
     {{0, "Z1", "=2"}, {0, "E1", "=SEQUENCE(Z1)"}, {0, "D3", "=SEQUENCE(1,3)+Z1*0"}},
     {{0, "Z1", "=3"}}},
    // A standing spill grows into an earlier anchor's region, placed before it.
    {"GrowLaterIntoEarlier",
     1,
     {{0, "Z1", "=1"}, {0, "E1", "=SEQUENCE(3)+Z1*0"}, {0, "D3", "=SEQUENCE(1,Z1)"}},
     {{0, "Z1", "=3"}}},
    // A cycle holding a spill anchor, solved by iteration, against a standing spill in its layer.
    {"IterativeCycleAgainstStanding",
     1,
     {{0, "D3", "=SEQUENCE(1,3)"}, {0, "Z1", "=E1*0+1"}, {0, "E1", "=SEQUENCE(3)+Z1*0"}},
     {},
     true},
    // A dynamic reference reads the contested cell between the two anchors in address order.
    {"DynamicReaderBetweenAnchors",
     1,
     {{0, "Z1", "=3"},
      {0, "E1", "=IF(Z1=1,0,SEQUENCE(3))"},
      {0, "D3", "=SEQUENCE(1,3)+Z1*0"},
      {0, "G1", "=INDIRECT(\"E3\")+Z1*0"}},
     {{0, "Z1", "=1"}}},
    // The same collision on two sheets in one layer, standing in opposite orders.
    {"TwoSheets",
     2,
     {{0, "Z1", "=3"},
      {1, "Z1", "=Sheet1!Z1"},
      {0, "D3", "=SEQUENCE(1,Z1)"},
      {0, "E1", "=SEQUENCE(Sheet2!Z1)"},
      {1, "E1", "=SEQUENCE(Z1)"},
      {1, "D3", "=SEQUENCE(1,Sheet1!Z1)"}},
     {}},
    // An earlier anchor releases cells a later whole-row spill needs; the row
    // spill weighs its footprint before building it.
    {"ShrinkReleaseBeforeRowSpill",
     1,
     {{0, "Z1", "=3"}, {0, "AA1", "=Z1"}, {0, "AA7", "=Z1"}, {0, "B2", "=IF(AA1=1,0,SEQUENCE(4))"}, {0, "A5", "=7:7"}},
     {{0, "Z1", "=1"}}},
    // A new whole-row spill is admitted against the pre-pass state while an
    // earlier anchor grows into its row.
    {"GrowIntoNewRowSpill",
     1,
     {{0, "Z1", "=3"}, {0, "AA1", "=Z1"}, {0, "AA7", "=Z1"}, {0, "B2", "=SEQUENCE(AA1)"}},
     {{0, "Z1", "=4"}, {0, "A5", "=7:7+AA7*0"}}},
};

class ParallelSpillCollision : public ::testing::TestWithParam<CollisionCase> {};

TEST_P(ParallelSpillCollision, ParallelMatchesSerial) {
  const CollisionCase& c = GetParam();
  Workbook serial = Build(c);
  ASSERT_TRUE(static_cast<bool>(serial.recalc_full(eval::default_registry())));
  const std::vector<std::string> want = Snapshot(serial);
  for (const std::uint32_t threads : {2U, 4U, 8U}) {
    for (int round = 0; round < 10; ++round) {
      Workbook parallel = Build(c);
      eval::SchedulerConfig cfg;
      cfg.num_threads = threads;
      ASSERT_TRUE(static_cast<bool>(parallel.recalc_full_parallel(eval::default_registry(), cfg, nullptr)));
      ASSERT_EQ(Snapshot(parallel), want) << c.name << " threads=" << threads << " round=" << round;
    }
  }
}

INSTANTIATE_TEST_SUITE_P(Cases, ParallelSpillCollision, ::testing::ValuesIn(kCases),
                         [](const ::testing::TestParamInfo<CollisionCase>& param_info) {
                           return std::string(param_info.param.name);
                         });

// The standing spill keeps its cells: an earlier anchor that collides with it
// is blocked on a full recalc, as Excel leaves such a book.
TEST(ParallelSpillCollisionWinner, StandingSpillBlocksEarlierAnchor) {
  Workbook wb = Build(kCases[0]);
  eval::SchedulerConfig cfg;
  cfg.num_threads = 4U;
  ASSERT_TRUE(static_cast<bool>(wb.recalc_full_parallel(eval::default_registry(), cfg, nullptr)));
  const std::vector<std::string> got = Snapshot(wb);
  const auto has = [&](const std::string& cell) { return std::find(got.begin(), got.end(), cell) != got.end(); };
  EXPECT_TRUE(has(Where(0, 0, 4) + "=#" + std::to_string(static_cast<int>(ErrorCode::Spill))));
  EXPECT_TRUE(has(Where(0, 2, 3) + "=" + std::to_string(1.0)));
  EXPECT_TRUE(has(Where(0, 2, 4) + "=" + std::to_string(2.0)));
  EXPECT_TRUE(has(Where(0, 2, 5) + "=" + std::to_string(3.0)));
}

std::atomic<int> g_host_calls{0};

eval::HostCallOutcome CountAndEcho(eval::HostCall& call, void* /*data*/) {
  g_host_calls.fetch_add(1, std::memory_order_relaxed);
  return call.set_result_value(Value::number(call.arg(0U).values[0].as_number())) ? eval::HostCallOutcome::kOk
                                                                                  : eval::HostCallOutcome::kFailed;
}

// A new whole-row spill whose footprint a worker refused against a region an
// earlier anchor releases in the same pass is evaluated again on the caller,
// so a thread-safe host function in it runs twice where the serial walk runs
// it once. The values agree.
TEST(ParallelSpillCollisionHost, RefusedRowSpillEvaluatedAgainCallsTheHostTwice) {
  const auto build = [] {
    Workbook wb = Workbook::create();
    eval::HostFunctionSpec spec;
    spec.name = "ECHO";
    spec.params.push_back(eval::HostParamSpec{"x", std::nullopt, eval::HostParamKind::kValue, false});
    spec.thread_safe = true;
    spec.callback = &CountAndEcho;
    EXPECT_TRUE(static_cast<bool>(wb.add_host_function(spec)));
    // AB1 puts B2 in the newcomer's layer, so the two run on the pool together.
    for (const Entry& e : std::vector<Entry>{{0, "Z1", "=3"},
                                             {0, "AA1", "=Z1"},
                                             {0, "AB1", "=AA1"},
                                             {0, "AA7", "=Z1"},
                                             {0, "B2", "=IF(AB1=1,0,SEQUENCE(4))"}}) {
      Enter(wb, e);
      EXPECT_TRUE(static_cast<bool>(wb.recalc_full(eval::default_registry())));
    }
    Enter(wb, Entry{0, "Z1", "=1"});
    Enter(wb, Entry{0, "A5", "=7:7+ECHO(AA7)*0"});
    return wb;
  };
  Workbook serial = build();
  g_host_calls.store(0);
  ASSERT_TRUE(static_cast<bool>(serial.recalc(eval::default_registry())));
  const int serial_calls = g_host_calls.load();
  Workbook parallel = build();
  g_host_calls.store(0);
  eval::SchedulerConfig cfg;
  cfg.num_threads = 4U;
  ASSERT_TRUE(static_cast<bool>(parallel.recalc_parallel(eval::default_registry(), cfg, nullptr)));
  const int parallel_calls = g_host_calls.load();
  EXPECT_EQ(Snapshot(parallel), Snapshot(serial));
  EXPECT_EQ(serial_calls, 1);
  EXPECT_EQ(parallel_calls, 2);
}

}  // namespace
}  // namespace formulon
