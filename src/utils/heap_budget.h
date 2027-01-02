// Asks whether the module's heap can hold what is about to be allocated.
//
// A WASM module aborts when `operator new` fails, so a growth that follows the size of a workbook asks first and
// reports `kOutOfMemory` instead. Native builds always answer yes.

#ifndef FORMULON_UTILS_HEAP_BUDGET_H_
#define FORMULON_UTILS_HEAP_BUDGET_H_

#include <array>
#include <cstddef>
#include <cstdint>
#include <initializer_list>

#include "utils/error.h"
#include "utils/expected.h"

namespace formulon {

/// Kept free by every question on top of what is asked for: the small growths until the next question, and the path
/// that reports a refusal and frees what was built.
inline constexpr std::uint64_t kHeapReserveBytes = 32ULL * 1024ULL * 1024ULL;

/// The sizes of allocations held at the same time.
class HeapBlocks {
 public:
  static constexpr std::size_t kCapacity = 20U;

  HeapBlocks() = default;
  HeapBlocks(std::initializer_list<std::uint64_t> sizes) {
    for (const std::uint64_t size : sizes) {
      add(size);
    }
  }

  void add(std::uint64_t size) {
    if (size != 0U) {
      sizes_[count_++] = size;
      total_ += size;
    }
  }
  void add(const HeapBlocks& more) {
    for (const std::uint64_t size : more) {
      add(size);
    }
  }
  const std::uint64_t* begin() const noexcept { return sizes_.data(); }
  const std::uint64_t* end() const noexcept { return sizes_.data() + count_; }
  bool empty() const noexcept { return count_ == 0U; }
  std::uint64_t total() const noexcept { return total_; }

 private:
  std::array<std::uint64_t, kCapacity> sizes_{};
  std::size_t count_ = 0U;
  std::uint64_t total_ = 0U;
};

/// Refuses with `kOutOfMemory` (`part=heap requested=<bytes>`, the reserve included) when the heap cannot hold
/// `blocks` together with the reserve.
Expected<void, Error> check_heap(const HeapBlocks& blocks);

/// Whether the reserve alone is free. Asked for every cell of a load, so it clears no block list.
inline Expected<void, Error> check_heap() {
  static constexpr HeapBlocks kNone;
  return check_heap(kNone);
}

/// The next size of a list that doubles, when it is full; 0 while it has room.
template <typename List>
std::uint64_t next_list_bytes(const List& list) {
  return list.size() == list.capacity() ? std::uint64_t{2U} * list.size() * sizeof(typename List::value_type) : 0U;
}

/// Asks for the next size of a growing text or byte buffer once it holds less than `more` bytes and 4 MiB free, so a
/// row of a sheet or an entry of a table is appended without a question of its own.
template <typename Buffer>
Expected<void, Error> check_room_to_append(const Buffer& buffer, std::uint64_t more = 0U) {
  const std::uint64_t wanted = more + 4ULL * 1024ULL * 1024ULL;
  return buffer.capacity() - buffer.size() >= wanted ? Expected<void, Error>::Ok()
                                                     : check_heap({std::uint64_t{2U} * buffer.capacity() + wanted});
}

/// Test-only: a native build answers as a heap with `free_bytes` left would. With `only_question` not negative, only
/// the question of that index, counted from this call, is asked of that heap and the others pass.
void set_heap_for_testing(std::uint64_t free_bytes, std::int64_t only_question = -1);

/// Test-only: restores the unlimited heap; returns the questions asked since it was limited.
std::int64_t reset_heap_for_testing();

}  // namespace formulon

#endif  // FORMULON_UTILS_HEAP_BUDGET_H_
