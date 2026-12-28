//
// A simple bump-allocating arena for trivially-destructible payloads.
//
// The arena owns a singly-linked list of heap chunks. `allocate()` hands out
// aligned slices of the head chunk; when the head runs out of room we allocate
// a fresh chunk whose size doubles up to a 1 MiB cap (or grows to fit the
// current request, whichever is larger). No destructors are ever invoked:
// callers must only store trivially-destructible types, which is enforced by
// `static_assert` on the `create<T>()` entry points.
//
// Rationale:
//   - `-fno-exceptions` means we cannot rely on `operator new` to throw on
//     allocation failure. We use `std::malloc` so failure is a clean
//     `nullptr` which we propagate back to the caller.
//   - Trivially-destructible objects dominate AST payloads; a bump
//     allocator removes per-node `delete` traffic and keeps parse
//     working-set memory contiguous.
//
// The implementation is header-only and inline so the arena can be used from
// any translation unit without a separate object file.

#ifndef FORMULON_UTILS_ARENA_H_
#define FORMULON_UTILS_ARENA_H_

#include <cstddef>
#include <cstdint>
#include <cstdlib>
#include <cstring>
#include <new>
#include <string_view>
#include <type_traits>
#include <utility>

#if defined(__SANITIZE_ADDRESS__)
#define FORMULON_ARENA_ASAN 1
#elif defined(__has_feature)
#if __has_feature(address_sanitizer)
#define FORMULON_ARENA_ASAN 1
#endif
#endif
#ifdef FORMULON_ARENA_ASAN
#include <sanitizer/asan_interface.h>
#endif

namespace formulon {

/// Bump allocator for trivially-destructible payloads.
///
/// `Arena` is not thread-safe: concurrent writers must synchronise externally.
/// Allocation failures surface as `nullptr`; the arena never terminates the
/// process on its own.
/// Size of an arena's first chunk unless the caller asks for another.
inline constexpr std::size_t kDefaultArenaChunkBytes = 4096;

/// Byte written over released storage in builds with assertions.
inline constexpr unsigned char kReleasedByte = 0xDD;

class Arena {
 public:
  /// Builds an empty arena. The first chunk is allocated lazily on the first
  /// `allocate()` request, sized to `initial_chunk_bytes`.
  explicit Arena(std::size_t initial_chunk_bytes = kDefaultArenaChunkBytes, std::size_t max_bytes = SIZE_MAX) noexcept
      : initial_chunk_bytes_(initial_chunk_bytes == 0 ? kDefaultArenaChunkBytes : initial_chunk_bytes),
        next_chunk_bytes_(initial_chunk_bytes_),
        max_bytes_(max_bytes) {}

  /// Releases every owned chunk.
  ~Arena() { release_all(); }

  Arena(const Arena&) = delete;
  Arena& operator=(const Arena&) = delete;

  /// Transfers ownership of every chunk from `other`, leaving it empty.
  Arena(Arena&& other) noexcept { take(other); }

  /// Transfers ownership of every chunk from `other`, releasing whatever this
  /// arena previously owned.
  Arena& operator=(Arena&& other) noexcept {
    if (this != &other) {
      release_all();
      take(other);
    }
    return *this;
  }

  /// Returns an aligned pointer to `bytes` of raw storage, or `nullptr` if the
  /// underlying chunk allocation failed. `alignment` must be a power of two.
  void* allocate(std::size_t bytes, std::size_t alignment) noexcept {
    if (bytes == 0) {
      bytes = 1;
    }
    if (alignment == 0 || (alignment & (alignment - 1)) != 0) {
      return nullptr;
    }

    if (head_ != nullptr) {
      void* p = try_allocate_in(head_, bytes, alignment);
      if (p != nullptr) {
        return p;
      }
    }

    // Head is either missing or too full. Size the new chunk so it can satisfy
    // the current request even after worst-case alignment padding.
    const std::size_t alignment_padding = alignment - 1;
    if (bytes > SIZE_MAX - alignment_padding) {
      exhausted_ = true;
      return nullptr;
    }
    const std::size_t needed = bytes + alignment_padding;
    std::size_t chunk_bytes = next_chunk_bytes_;
    if (chunk_bytes < needed) {
      chunk_bytes = needed;
    }
    if (chunk_bytes > max_bytes_ - bytes_allocated_) {
      exhausted_ = true;
      return nullptr;
    }
    Chunk* c = new_chunk(chunk_bytes);
    if (c == nullptr) {
      exhausted_ = true;
      return nullptr;
    }
    c->next = head_;
    head_ = c;
    ++chunk_count_;
    // The new chunk was checked against the remaining max_bytes_ budget above.
    bytes_allocated_ += c->capacity;

    // Advance the default growth policy: double up to kMaxChunkBytes.
    if (next_chunk_bytes_ < kMaxChunkBytes) {
      std::size_t doubled = next_chunk_bytes_ * 2;
      if (doubled < next_chunk_bytes_) {
        doubled = kMaxChunkBytes;  // overflow guard
      }
      next_chunk_bytes_ = doubled > kMaxChunkBytes ? kMaxChunkBytes : doubled;
    }

    return try_allocate_in(head_, bytes, alignment);
  }

  /// Allocates and constructs a single `T`, forwarding `args...`. `T` must be
  /// trivially destructible because the arena never calls destructors.
  template <class T, class... Args>
  T* create(Args&&... args) {
    static_assert(std::is_trivially_destructible_v<T>,
                  "Arena only stores trivially-destructible types (no destructors are called)");
    static_assert((alignof(T) & (alignof(T) - 1)) == 0, "alignof(T) must be a power of two");
    void* raw = allocate(sizeof(T), alignof(T));
    if (raw == nullptr) {
      return nullptr;
    }
    return ::new (raw) T(std::forward<Args>(args)...);
  }

  /// Allocates an uninitialised contiguous array of `n` `T`s. `T` must be
  /// trivially destructible. The returned pointer is nullptr if allocation
  /// fails or if `n * sizeof(T)` would overflow.
  template <class T>
  T* create_array(std::size_t n) {
    static_assert(std::is_trivially_destructible_v<T>,
                  "Arena only stores trivially-destructible types (no destructors are called)");
    static_assert((alignof(T) & (alignof(T) - 1)) == 0, "alignof(T) must be a power of two");
    if (n == 0) {
      return nullptr;
    }
    if (n > SIZE_MAX / sizeof(T)) {
      exhausted_ = true;
      return nullptr;
    }
    void* raw = allocate(sizeof(T) * n, alignof(T));
    return static_cast<T*>(raw);
  }

  /// Copies `src` into arena memory and returns a view of the copy. The
  /// stored bytes are NUL-terminated so callers can treat the storage as a
  /// C string; the returned view's length excludes the terminator. Returns an
  /// empty view on allocation failure or empty input.
  std::string_view intern(std::string_view src) noexcept {
    if (src.empty()) {
      return {};
    }
    void* raw = allocate(src.size() + 1, alignof(char));
    if (raw == nullptr) {
      return {};
    }
    auto* dst = static_cast<char*>(raw);
    std::memcpy(dst, src.data(), src.size());
    dst[src.size()] = '\0';
    return std::string_view(dst, src.size());
  }

  /// Returns the total bytes handed out to callers across every chunk.
  std::size_t bytes_used() const noexcept {
    std::size_t sum = 0;
    for (const Chunk* c = head_; c != nullptr; c = c->next) {
      sum += c->used;
    }
    return sum;
  }

  /// Returns the total capacity of every owned chunk.
  std::size_t bytes_allocated() const noexcept { return bytes_allocated_; }

  /// Returns the configured size of the first chunk (and the reset growth
  /// baseline). This is configuration only; reading it does not mutate the
  /// arena.
  std::size_t initial_chunk_bytes() const noexcept { return initial_chunk_bytes_; }

  /// Returns the configured upper bound for total owned chunk capacity.
  std::size_t max_bytes() const noexcept { return max_bytes_; }

  /// Returns the number of chunks currently owned.
  std::size_t chunk_count() const noexcept { return chunk_count_; }

  /// True when an allocation failed because the arena could not obtain more
  /// storage. This remains set until `reset()` so callers can distinguish
  /// resource exhaustion from a legitimate empty text value or #NUM! result.
  bool exhausted() const noexcept { return exhausted_; }

  /// Releases every chunk except the most-recently-added (which is reset to
  /// empty). If the arena currently owns no chunks this is a no-op. After
  /// `reset()` the arena may be reused; the retained chunk is typically the
  /// largest one, so subsequent allocations often avoid re-growing.
  void reset() noexcept {
    if (head_ == nullptr) {
      exhausted_ = false;
      return;
    }
    Chunk* keep = head_;
    Chunk* older = keep->next;
    while (older != nullptr) {
      Chunk* next = older->next;
      bytes_allocated_ -= older->capacity;
      --chunk_count_;
      free_chunk(older);
      older = next;
    }
    keep->next = nullptr;
    mark_released(keep);
    forbid_access(keep);
    keep->used = 0;
    head_ = keep;
    next_chunk_bytes_ = initial_chunk_bytes_;
    exhausted_ = false;
  }

 private:
  struct Chunk {
    Chunk* next;
    std::size_t capacity;
    std::size_t used;
    // `data` is the payload; sized by the allocator. We over-allocate the
    // surrounding buffer (see `new_chunk`) so the usable bytes start here.
    alignas(std::max_align_t) unsigned char data[1];
  };

  // @limit: internal
  static constexpr std::size_t kMaxChunkBytes = 1u << 20;  // 1 MiB

  static void* try_allocate_in(Chunk* c, std::size_t bytes, std::size_t alignment) noexcept {
    const std::uintptr_t base = reinterpret_cast<std::uintptr_t>(c->data);
    const std::uintptr_t alignment_u = static_cast<std::uintptr_t>(alignment);
    const std::uintptr_t mask = alignment_u - 1U;
    // Sum only the low alignment bits of `base` and `used`, so the cursor never wraps.
    std::uintptr_t cursor_mod = (base & mask) + (static_cast<std::uintptr_t>(c->used) & mask);
    if (cursor_mod >= alignment_u) {
      cursor_mod -= alignment_u;
    }
    const std::size_t pad = cursor_mod == 0U ? 0U : alignment - static_cast<std::size_t>(cursor_mod);
    const std::size_t remaining = c->capacity - c->used;
    if (pad > remaining || bytes > remaining - pad) {
      return nullptr;
    }
    const std::size_t offset = c->used + pad;
    c->used = offset + bytes;
    allow_access(c->data + offset, bytes);
    return reinterpret_cast<void*>(base + static_cast<std::uintptr_t>(offset));
  }

  static Chunk* new_chunk(std::size_t capacity) noexcept {
    // Place the Chunk header in the same allocation as its data; the `data`
    // array is just a placeholder that marks where the payload begins.
    const std::size_t header_bytes = offsetof(Chunk, data);
    if (header_bytes > SIZE_MAX - capacity) {
      return nullptr;
    }
    const std::size_t total = header_bytes + capacity;
    void* raw = std::malloc(total);
    if (raw == nullptr) {
      return nullptr;
    }
    auto* c = static_cast<Chunk*>(raw);
    c->next = nullptr;
    c->capacity = capacity;
    c->used = 0;
    return c;
  }

#ifdef FORMULON_ARENA_ASAN
  /// Makes any access to the kept chunk a report until `allocate` hands the bytes out.
  static void forbid_access(Chunk* c) noexcept { __asan_poison_memory_region(c->data, c->capacity); }

  /// Out of line: inlined into `allocate`, GCC warns that the call reads uninitialised storage.
  [[gnu::noinline]] static void allow_access(void* p, std::size_t bytes) noexcept {
    __asan_unpoison_memory_region(p, bytes);
  }
#else
  static void forbid_access(Chunk* /*c*/) noexcept {}
  static void allow_access(void* /*p*/, std::size_t /*bytes*/) noexcept {}
#endif

  /// With assertions, overwrites the bytes handed out so that a stale view does not read its old value.
  static void mark_released([[maybe_unused]] Chunk* c) noexcept {
#ifndef NDEBUG
    allow_access(c->data, c->used);  // Alignment padding stays forbidden until here.
    std::memset(c->data, kReleasedByte, c->used);
#endif
  }

  static void free_chunk(Chunk* c) noexcept {
    mark_released(c);
    std::free(c);
  }

  /// Steals `other`'s state and leaves it empty. This arena must own nothing.
  void take(Arena& other) noexcept {
    head_ = other.head_;
    initial_chunk_bytes_ = other.initial_chunk_bytes_;
    next_chunk_bytes_ = other.next_chunk_bytes_;
    chunk_count_ = other.chunk_count_;
    bytes_allocated_ = other.bytes_allocated_;
    max_bytes_ = other.max_bytes_;
    exhausted_ = other.exhausted_;
    other.head_ = nullptr;
    other.chunk_count_ = 0;
    other.bytes_allocated_ = 0;
    other.next_chunk_bytes_ = other.initial_chunk_bytes_;
    other.exhausted_ = false;
  }

  void release_all() noexcept {
    Chunk* c = head_;
    while (c != nullptr) {
      Chunk* next = c->next;
      free_chunk(c);
      c = next;
    }
    head_ = nullptr;
    chunk_count_ = 0;
    bytes_allocated_ = 0;
    next_chunk_bytes_ = initial_chunk_bytes_;
    exhausted_ = false;
  }

  Chunk* head_ = nullptr;
  std::size_t initial_chunk_bytes_ = kDefaultArenaChunkBytes;
  std::size_t next_chunk_bytes_ = kDefaultArenaChunkBytes;
  std::size_t chunk_count_ = 0;
  std::size_t bytes_allocated_ = 0;
  std::size_t max_bytes_ = SIZE_MAX;
  bool exhausted_ = false;
};

}  // namespace formulon

#endif  // FORMULON_UTILS_ARENA_H_
