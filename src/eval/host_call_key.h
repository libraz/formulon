// Byte encoding of an asynchronous host call's identity: entry, date system and arguments.
//
// Two calls share a token exactly when their encoded keys are equal. Not part of the public API.

#ifndef FORMULON_EVAL_HOST_CALL_KEY_H_
#define FORMULON_EVAL_HOST_CALL_KEY_H_

#include <cstddef>
#include <cstdint>
#include <cstring>
#include <limits>
#include <string_view>

namespace formulon {
namespace eval {

struct HostArg;

namespace detail {

class KeyWriter {
 public:
  KeyWriter(char* bytes, std::size_t capacity) : bytes_(bytes), capacity_(capacity) {}

  void byte(std::uint8_t value) { raw(&value, sizeof(value)); }
  void u16(std::uint16_t value) {
    std::uint8_t bytes[2] = {static_cast<std::uint8_t>(value), static_cast<std::uint8_t>(value >> 8U)};
    raw(bytes, sizeof(bytes));
  }
  void u32(std::uint32_t value) {
    std::uint8_t bytes[4];
    for (std::size_t i = 0; i < sizeof(bytes); ++i) {
      bytes[i] = static_cast<std::uint8_t>(value >> (i * 8U));
    }
    raw(bytes, sizeof(bytes));
  }
  void u64(std::uint64_t value) {
    std::uint8_t bytes[8];
    for (std::size_t i = 0; i < sizeof(bytes); ++i) {
      bytes[i] = static_cast<std::uint8_t>(value >> (i * 8U));
    }
    raw(bytes, sizeof(bytes));
  }
  void string(std::string_view value) {
    u64(static_cast<std::uint64_t>(value.size()));
    raw(value.data(), value.size());
  }
  void raw(const void* source, std::size_t size) {
    if (size > std::numeric_limits<std::size_t>::max() - position_) {
      valid_ = false;
      return;
    }
    if (bytes_ != nullptr && size != 0U) {
      if (position_ > capacity_ || size > capacity_ - position_) {
        valid_ = false;
        return;
      }
      std::memcpy(bytes_ + position_, source, size);
    }
    position_ += size;
  }
  std::size_t size() const noexcept { return position_; }
  bool valid() const noexcept { return valid_; }

 private:
  char* bytes_;
  std::size_t capacity_;
  std::size_t position_ = 0;
  bool valid_ = true;
};

/// Encodes a call key into `out`; a writer over a null buffer only measures it.
void encode_key(std::uint64_t entry_id, bool date1904, const HostArg* args, std::uint32_t arg_count, KeyWriter& out);

/// Hashes an encoded call key.
std::size_t hash_key(std::string_view key) noexcept;

}  // namespace detail
}  // namespace eval
}  // namespace formulon

#endif  // FORMULON_EVAL_HOST_CALL_KEY_H_
