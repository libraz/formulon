//
// Little-endian fields of a style capture (`snapshot_range_style`).

#ifndef FORMULON_STYLE_CAPTURE_BYTES_H_
#define FORMULON_STYLE_CAPTURE_BYTES_H_

#include <cstddef>
#include <cstdint>
#include <string>
#include <vector>

namespace formulon {

inline void append_u32(std::vector<std::uint8_t>& out, std::uint32_t value) {
  for (int shift = 0; shift < 32; shift += 8) {
    out.push_back(static_cast<std::uint8_t>((value >> shift) & 0xFFU));
  }
}

inline void put_u32_at(std::vector<std::uint8_t>& out, std::size_t pos, std::uint32_t value) {
  for (int shift = 0; shift < 32; shift += 8) {
    out[pos++] = static_cast<std::uint8_t>((value >> shift) & 0xFFU);
  }
}

class ByteReader {
 public:
  ByteReader(const std::uint8_t* bytes, std::size_t len) : bytes_(bytes), len_(len) {}
  bool u8(std::uint8_t& out) {
    if (pos_ + 1U > len_) {
      return false;
    }
    out = bytes_[pos_++];
    return true;
  }
  bool u32(std::uint32_t& out) {
    if (pos_ + 4U > len_) {
      return false;
    }
    out = 0U;
    for (int shift = 0; shift < 32; shift += 8) {
      out |= static_cast<std::uint32_t>(bytes_[pos_++]) << shift;
    }
    return true;
  }
  /// The next `count` bytes as text.
  bool text(std::uint32_t count, std::string& out) {
    if (count > len_ - pos_) {
      return false;
    }
    out.assign(reinterpret_cast<const char*>(bytes_ + pos_), count);
    pos_ += count;
    return true;
  }
  bool at_end() const { return pos_ == len_; }

 private:
  const std::uint8_t* bytes_;
  std::size_t len_;
  std::size_t pos_ = 0;
};

}  // namespace formulon

#endif  // FORMULON_STYLE_CAPTURE_BYTES_H_
