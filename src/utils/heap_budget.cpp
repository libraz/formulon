#include "utils/heap_budget.h"

#include <array>
#include <atomic>
#include <cstddef>
#include <cstdint>
#include <string>

#if defined(__EMSCRIPTEN__)
#include <emscripten/emmalloc.h>
#endif

#include "utils/error.h"
#include "utils/expected.h"

namespace formulon {
namespace {

#if defined(__EMSCRIPTEN__)

bool HeapHolds(const HeapBlocks& blocks) {
  if (emmalloc_unclaimed_heap_memory() >= blocks.total() + kHeapReserveBytes) {
    return true;
  }
  // Freed blocks inside the heap are not in that figure, so try. Calls by the allocator's own name: the compiler may
  // drop a `malloc` that is only freed again.
  std::array<void*, HeapBlocks::kCapacity + 1U> held{};
  std::size_t count = 0;
  held[count++] = emmalloc_malloc(static_cast<std::size_t>(kHeapReserveBytes));
  bool holds = held[0] != nullptr;
  for (const std::uint64_t size : blocks) {
    if (!holds || size > SIZE_MAX) {
      holds = false;
      break;
    }
    held[count] = emmalloc_malloc(static_cast<std::size_t>(size));
    holds = held[count++] != nullptr;
  }
  while (count != 0U) {
    emmalloc_free(held[--count]);
  }
  return holds;
}

#else

// Written by a test between loads, never concurrently with one, so relaxed order is enough.
std::atomic<bool> g_limited{false};
std::atomic<std::uint64_t> g_free_bytes{0U};
std::atomic<std::int64_t> g_only_question{-1};
std::atomic<std::int64_t> g_questions{0};

bool HeapHolds(const HeapBlocks& blocks) {
  if (!g_limited.load(std::memory_order_relaxed)) {
    return true;
  }
  const std::int64_t question = g_questions.fetch_add(1, std::memory_order_relaxed);
  const std::int64_t only = g_only_question.load(std::memory_order_relaxed);
  return (only >= 0 && question != only) ||
         g_free_bytes.load(std::memory_order_relaxed) >= blocks.total() + kHeapReserveBytes;
}

#endif

}  // namespace

Expected<void, Error> check_heap(const HeapBlocks& blocks) {
  if (HeapHolds(blocks)) {
    return Expected<void, Error>::Ok();
  }
  return make_error(FormulonErrorCode::kOutOfMemory, "not enough memory for the workbook",
                    "part=heap requested=" + std::to_string(blocks.total() + kHeapReserveBytes));
}

#if !defined(__EMSCRIPTEN__)

void set_heap_for_testing(std::uint64_t free_bytes, std::int64_t only_question) {
  g_free_bytes.store(free_bytes, std::memory_order_relaxed);
  g_only_question.store(only_question, std::memory_order_relaxed);
  g_questions.store(0, std::memory_order_relaxed);
  g_limited.store(true, std::memory_order_relaxed);
}

std::int64_t reset_heap_for_testing() {
  g_limited.store(false, std::memory_order_relaxed);
  return g_questions.load(std::memory_order_relaxed);
}

#endif

}  // namespace formulon
