// A stack whose first entries live inside the object, for the parser's
// per-parse and per-walk scratch.

#ifndef FORMULON_PARSER_INLINE_STACK_H_
#define FORMULON_PARSER_INLINE_STACK_H_

#include <array>
#include <cstddef>
#include <type_traits>
#include <vector>

namespace formulon {
namespace parser {
namespace detail {

/// A LIFO stack of trivially copyable entries: the first 32 live inline, and
/// the 33rd moves every entry to one heap vector, so the entries are always
/// contiguous and a typical formula's parse or walk does not allocate.
/// `back()`, `data()` and `operator[]` are invalidated by the next `push_back`.
template <typename T>
class InlineStack {
  static_assert(std::is_trivially_copyable<T>::value, "InlineStack copies entries bytewise");

 public:
  bool empty() const noexcept { return size_ == 0; }
  std::size_t size() const noexcept { return size_; }
  T* data() noexcept { return spilled() ? heap_.data() : inline_.data(); }
  const T* data() const noexcept { return spilled() ? heap_.data() : inline_.data(); }
  T& operator[](std::size_t i) noexcept { return data()[i]; }
  const T& operator[](std::size_t i) const noexcept { return data()[i]; }
  T& back() noexcept { return data()[size_ - 1]; }
  const T& back() const noexcept { return data()[size_ - 1]; }

  void push_back(const T& value) {
    if (!spilled()) {
      if (size_ < kInline) {
        inline_[size_++] = value;
        return;
      }
      heap_.reserve(2 * kInline);
      heap_.assign(inline_.begin(), inline_.end());
    }
    heap_.push_back(value);
    ++size_;
  }
  void pop_back() noexcept { truncate(size_ - 1); }
  /// Drops the entries at and past `n`, which is at most `size()`.
  void truncate(std::size_t n) noexcept {
    size_ = n;
    if (spilled()) {
      heap_.resize(n);
    }
  }

 private:
  static constexpr std::size_t kInline = 32;
  bool spilled() const noexcept { return !heap_.empty(); }

  std::array<T, kInline> inline_;  // entries at or past size_ are never read
  std::vector<T> heap_;            // every entry once the stack has outgrown inline_
  std::size_t size_ = 0;
};

}  // namespace detail
}  // namespace parser
}  // namespace formulon

#endif  // FORMULON_PARSER_INLINE_STACK_H_
