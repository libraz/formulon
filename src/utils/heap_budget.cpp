#include "utils/heap_budget.h"

#include <array>
#include <atomic>
#include <cassert>
#include <cstddef>
#include <cstdint>
#include <initializer_list>
#include <numeric>
#include <string>

#if defined(__EMSCRIPTEN__)
#include <emscripten/emmalloc.h>
#endif

#include "utils/error.h"
#include "utils/expected.h"

namespace formulon {
namespace {

std::uint64_t Sum(const std::uint64_t* first, const std::uint64_t* last) {
  return std::accumulate(first, last, std::uint64_t{0U});
}

#if defined(__EMSCRIPTEN__)

// Whether the heap holds the blocks at [first, last), at most `HeapBlocks::kCapacity`, and the reserve: `wanted` bytes.
bool HeapHolds(const std::uint64_t* first, const std::uint64_t* last, std::uint64_t wanted) {
  if (emmalloc_unclaimed_heap_memory() >= wanted) {
    return true;
  }
  // Freed blocks inside the heap are not in that figure, so try. Calls by the allocator's own name: the compiler may
  // drop a `malloc` that is only freed again.
  std::array<void*, HeapBlocks::kCapacity + 1U> held{};
  std::size_t count = 0;
  held[count++] = emmalloc_malloc(static_cast<std::size_t>(kHeapReserveBytes));
  bool holds = held[0] != nullptr;
  for (; holds && first != last; ++first) {
    if (*first > SIZE_MAX) {
      holds = false;
    } else if (*first != 0U) {
      held[count] = emmalloc_malloc(static_cast<std::size_t>(*first));
      holds = held[count++] != nullptr;
    }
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

bool HeapHolds(const std::uint64_t* /*first*/, const std::uint64_t* /*last*/, std::uint64_t wanted) {
  if (!g_limited.load(std::memory_order_relaxed)) {
    return true;
  }
  const std::int64_t question = g_questions.fetch_add(1, std::memory_order_relaxed);
  const std::int64_t only = g_only_question.load(std::memory_order_relaxed);
  return (only >= 0 && question != only) || g_free_bytes.load(std::memory_order_relaxed) >= wanted;
}

#endif

Expected<void, Error> Ask(const std::uint64_t* first, const std::uint64_t* last) {
  const std::uint64_t wanted = Sum(first, last) + kHeapReserveBytes;
  if (HeapHolds(first, last, wanted)) {
    return Expected<void, Error>::Ok();
  }
  return make_error(FormulonErrorCode::kOutOfMemory, "not enough memory for the workbook",
                    "part=heap requested=" + std::to_string(wanted));
}

}  // namespace

HeapBlocks::HeapBlocks(std::initializer_list<std::uint64_t> sizes) {
  for (const std::uint64_t size : sizes) {
    add(size);
  }
}

void HeapBlocks::add(std::uint64_t size) {
  if (size != 0U) {
    assert(count_ < kCapacity);
    sizes_[count_++] = size;
  }
}

void HeapBlocks::add(const HeapBlocks& more) {
  for (const std::uint64_t size : more) {
    add(size);
  }
}

std::uint64_t HeapBlocks::total() const noexcept {
  return Sum(begin(), end());
}

Expected<void, Error> check_heap(const HeapBlocks& blocks) {
  return Ask(blocks.begin(), blocks.end());
}

Expected<void, Error> check_heap(std::initializer_list<std::uint64_t> sizes) {
  assert(sizes.size() <= HeapBlocks::kCapacity);
  return Ask(sizes.begin(), sizes.end());
}

Expected<void, Error> detail::check_room_to_append(std::size_t size, std::size_t capacity, std::uint64_t more) {
  const std::uint64_t wanted = more + 4ULL * 1024ULL * 1024ULL;
  return capacity - size >= wanted ? Expected<void, Error>::Ok() : check_heap({std::uint64_t{2U} * capacity + wanted});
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
