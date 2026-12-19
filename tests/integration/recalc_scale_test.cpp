//
// Registration-scale guard for compact range dependencies.
//
// A lookup dragged down a column is the shape that turns a per-cell
// dependency graph into hundreds of megabytes: one
// `VLOOKUP(A2, Sheet2!$A$1:$F$50000, 3, FALSE)` covers 300,000 cells, and a
// thousand copies of it would be 300 million permanently resident edges
// across the graph's three indexes. Registered as one interned rectangle the
// same workbook contributes no range-derived node at all, so the graph
// footprint has to stay proportional to the formulas themselves and
// registration has to finish in seconds. Loading a workbook whose formulas
// watch a whole populated column is held to the same linear bar.
//
// Lives in its own `SLOW`-labelled executable: a thousand registrations over
// a large rectangle is far above the fast tier's per-case budget.

#include <atomic>
#include <chrono>
#include <cstdint>
#include <cstdlib>
#include <new>
#include <string>
#include <utility>
#include <vector>

#include "eval/dep_graph.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "value.h"
#include "workbook.h"

// Sanitizers intercept the allocator, so the counter is compiled out under them.
#if defined(__SANITIZE_ADDRESS__) || defined(__SANITIZE_THREAD__)
#define FORMULON_SCALE_COUNTS_ALLOCATIONS 0
#elif defined(__has_feature)
#if __has_feature(address_sanitizer) || __has_feature(thread_sanitizer)
#define FORMULON_SCALE_COUNTS_ALLOCATIONS 0
#endif
#endif
#ifndef FORMULON_SCALE_COUNTS_ALLOCATIONS
#define FORMULON_SCALE_COUNTS_ALLOCATIONS 1
#endif

// Counts every allocation in this executable, so a test can bound the
// allocations of the one call it measures.
std::atomic<std::uint64_t> g_allocations{0U};

#if FORMULON_SCALE_COUNTS_ALLOCATIONS

void* counted_allocation(std::size_t size) {
  g_allocations.fetch_add(1U, std::memory_order_relaxed);
  if (void* block = std::malloc(size != 0U ? size : 1U)) {
    return block;
  }
  std::abort();
}

void* operator new(std::size_t size) {
  return counted_allocation(size);
}
void* operator new[](std::size_t size) {
  return counted_allocation(size);
}
void operator delete(void* block) noexcept {
  std::free(block);
}
void operator delete[](void* block) noexcept {
  std::free(block);
}
void operator delete(void* block, std::size_t) noexcept {
  std::free(block);
}
void operator delete[](void* block, std::size_t) noexcept {
  std::free(block);
}
#endif

namespace formulon {
namespace {

TEST(RecalcScaleSlow, DraggedLookupOverLargeTableKeepsGraphFootprintFlat) {
  Workbook wb = Workbook::create();
  wb.add_sheet("Sheet2");

  constexpr std::uint32_t kFormulaCount = 1000U;
  const auto started = std::chrono::steady_clock::now();
  for (std::uint32_t row = 0; row < kFormulaCount; ++row) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_value(0U, row, 0U, Value::number(row + 1.0))));
    ASSERT_TRUE(static_cast<bool>(
        wb.set_cell_formula(0U, row, 1U, "=VLOOKUP(A" + std::to_string(row + 1U) + ",Sheet2!$A$1:$F$50000,3,FALSE)")));
  }
  const auto elapsed = std::chrono::steady_clock::now() - started;

  // Two nodes per formula: the lookup key it reads and the formula itself.
  // The 300,000-cell rectangle contributes none.
  EXPECT_EQ(wb.recalc_engine().dep_graph().node_count(), 2U * kFormulaCount);
  EXPECT_LT(std::chrono::duration_cast<std::chrono::seconds>(elapsed).count(), 10);
}

// Allocations and authored edges of loading `rows` literals in column A, each
// paired with a formula in column B watching the whole of column A.
struct WatcherLoad {
  std::uint64_t allocations = 0U;
  std::size_t authored_edges = 0U;
  std::size_t graph_nodes = 0U;
  bool last_is_full_column = false;
};

WatcherLoad LoadWholeColumnWatchers(std::uint32_t rows) {
  std::vector<std::uint8_t> bytes;
  {
    Workbook wb = Workbook::create();
    // Literals first so building the fixture through the live API does not
    // itself pay the per-write watcher walk being measured on load.
    for (std::uint32_t row = 0; row < rows; ++row) {
      EXPECT_TRUE(static_cast<bool>(wb.set_cell_value(0U, row, 0U, Value::number(row + 1.0))));
    }
    // `ROWS(A:A)` alone reads no values and registers nothing; the untaken
    // IF branch keeps a genuine whole-column watch at O(1) evaluation cost.
    for (std::uint32_t row = 0; row < rows; ++row) {
      EXPECT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row, 1U, "=IF(FALSE,A:A,ROWS(A:A))")));
    }
    auto written = io::write_ooxml(wb);
    EXPECT_TRUE(static_cast<bool>(written));
    if (!written) {
      return {};
    }
    bytes = std::move(written.value());
  }

  WatcherLoad result;
  const std::uint64_t allocations_before = g_allocations.load(std::memory_order_relaxed);
  auto loaded = io::read_ooxml(io::ByteSpan{bytes.data(), bytes.size()});
  result.allocations = g_allocations.load(std::memory_order_relaxed) - allocations_before;
  EXPECT_TRUE(static_cast<bool>(loaded));
  if (!loaded) {
    return result;
  }
  Workbook& wb = loaded.value().workbook;
  result.authored_edges = wb.recalc_engine().dep_graph().source_edge_count(eval::DepGraph::DependencySource::kAuthored);
  result.graph_nodes = wb.recalc_engine().dep_graph().node_count();
  EXPECT_TRUE(static_cast<bool>(wb.recalc(eval::default_registry())));
  const Cell* last = wb.sheet(0U).cell_at(rows - 1U, 1U);
  result.last_is_full_column =
      last != nullptr && last->cached_value.is_number() && last->cached_value.as_number() == 1048576.0;
  return result;
}

// Each literal lands under every watcher registered so far and each formula's
// rectangle spans every literal loaded so far. Load has to stay linear in the
// row count anyway: one graph edge per formula into the shared column node,
// and allocations that double, not quadruple, when the rows double.
TEST(RecalcScaleSlow, LoadingWholeColumnWatchersStaysLinear) {
  constexpr std::uint32_t kRows = 20000U;
  const WatcherLoad half = LoadWholeColumnWatchers(kRows);
  const WatcherLoad full = LoadWholeColumnWatchers(2U * kRows);
  EXPECT_EQ(half.authored_edges, kRows);
  EXPECT_EQ(full.authored_edges, 2U * kRows);
  // The graph's cells are the formulas, never the literals the watched column spans.
  EXPECT_EQ(half.graph_nodes, kRows);
  EXPECT_EQ(full.graph_nodes, 2U * kRows);
  EXPECT_TRUE(half.last_is_full_column);
  EXPECT_TRUE(full.last_is_full_column);
#if FORMULON_SCALE_COUNTS_ALLOCATIONS
  EXPECT_LE(100U * full.allocations, 205U * half.allocations);
#if defined(__GLIBCXX__) && defined(NDEBUG)
  // Coarse tripwire, measured on libstdc++ in a release build: 2,167,085 blocks
  // at 40,000 rows, about 54.2 per row with one graph edge and one
  // formula-membership entry per formula. Assertion builds allocate for their checks.
  // It catches one more allocation per row, but cannot say which structure made it.
  constexpr std::uint64_t kAllocationsPerRow = 55U;
  EXPECT_LT(full.allocations, kAllocationsPerRow * 2U * kRows);
#endif
#else
  GTEST_SKIP() << "allocation counting is compiled out under sanitizers";
#endif
}

// Every formula in column A measures column A itself. The measurement reads
// no values, so the column neither forms a cycle nor pays for N x N edges.
TEST(RecalcScaleSlow, SelfWatchingWholeColumnStaysLinear) {
  constexpr std::uint32_t kRows = 40000U;
  std::vector<std::uint8_t> bytes;
  {
    Workbook wb = Workbook::create();
    for (std::uint32_t row = 0; row < kRows; ++row) {
      ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row, 0U, "=ROWS(A:A)")));
    }
    auto written = io::write_ooxml(wb);
    ASSERT_TRUE(static_cast<bool>(written));
    bytes = std::move(written.value());
  }

  const auto started = std::chrono::steady_clock::now();
  auto loaded = io::read_ooxml(io::ByteSpan{bytes.data(), bytes.size()});
  ASSERT_TRUE(static_cast<bool>(loaded));
  Workbook& wb = loaded.value().workbook;
  auto stats = wb.recalc(eval::default_registry());
  const auto elapsed = std::chrono::steady_clock::now() - started;
  ASSERT_TRUE(static_cast<bool>(stats));
  EXPECT_EQ(stats.value().cycle_cells, 0U);
  EXPECT_LT(std::chrono::duration_cast<std::chrono::seconds>(elapsed).count(), 10);
  const Cell* last = wb.sheet(0U).cell_at(kRows - 1U, 0U);
  ASSERT_NE(last, nullptr);
  ASSERT_TRUE(last->cached_value.is_number());
  EXPECT_EQ(last->cached_value.as_number(), 1048576.0);
}

// Twenty thousand watchers of one whole column over twenty thousand formulas
// inside it. Interleaving the two columns makes every new formula land under
// every watcher registered so far; the shared range node keeps that at one
// stored edge per watcher instead of one per (watcher, formula) pair, and it
// reads the formulas through the sheet's formula membership.
TEST(RecalcScaleSlow, WatchersOverFormulaColumnStayLinear) {
  constexpr std::uint32_t kRows = 20000U;
  Workbook wb = Workbook::create();
  const auto started = std::chrono::steady_clock::now();
  for (std::uint32_t row = 0; row < kRows; ++row) {
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row, 0U, "=ROW()")));
    // The untaken branch registers the column watch at O(1) evaluation cost.
    ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0U, row, 1U, "=IF(FALSE,A:A,ROW())")));
  }
  auto stats = wb.recalc(eval::default_registry());
  const auto elapsed = std::chrono::steady_clock::now() - started;
  ASSERT_TRUE(static_cast<bool>(stats));
  EXPECT_EQ(stats.value().cycle_cells, 0U);
  const eval::DepGraph& graph = wb.recalc_engine().dep_graph();
  EXPECT_EQ(graph.source_edge_count(eval::DepGraph::DependencySource::kAuthored), kRows);
  const std::vector<eval::CellNodeId> watched = graph.dependencies_of(eval::CellNodeId{0U, 0U, 1U});
  ASSERT_EQ(watched.size(), 1U);
  EXPECT_EQ(graph.dependencies_of(watched.front()).size(), kRows);
  EXPECT_LT(std::chrono::duration_cast<std::chrono::seconds>(elapsed).count(), 10);
  const Cell* last = wb.sheet(0U).cell_at(kRows - 1U, 1U);
  ASSERT_NE(last, nullptr);
  ASSERT_TRUE(last->cached_value.is_number());
  EXPECT_EQ(last->cached_value.as_number(), static_cast<double>(kRows));
}

}  // namespace
}  // namespace formulon
