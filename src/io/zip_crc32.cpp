// CRC-32 (IEEE 802.3, reflected polynomial 0xEDB88320) for miniz.
//
// Compiled into the miniz target, which is built with USE_EXTERNAL_MZCRC, so
// this definition replaces miniz's byte-at-a-time loop. Slice-by-8 consumes
// eight bytes per step. The tables are built on first use, so they occupy
// zero-initialised storage rather than bytes in the binary.

#include <cstddef>
#include <cstdint>

#include "miniz.h"

namespace {

struct Crc32Tables {
  std::uint32_t slice[8][256];

  Crc32Tables() : slice{} {
    for (std::uint32_t i = 0; i < 256U; ++i) {
      std::uint32_t c = i;
      for (int bit = 0; bit < 8; ++bit) {
        c = (c >> 1) ^ (0xEDB88320U & (0U - (c & 1U)));
      }
      slice[0][i] = c;
    }
    for (std::uint32_t i = 0; i < 256U; ++i) {
      for (int s = 1; s < 8; ++s) {
        slice[s][i] = (slice[s - 1][i] >> 8) ^ slice[0][slice[s - 1][i] & 0xFFU];
      }
    }
  }
};

const Crc32Tables& tables() {
  static const Crc32Tables kTables;
  return kTables;
}

std::uint32_t load_le32(const unsigned char* p) {
  return static_cast<std::uint32_t>(p[0]) | (static_cast<std::uint32_t>(p[1]) << 8) |
         (static_cast<std::uint32_t>(p[2]) << 16) | (static_cast<std::uint32_t>(p[3]) << 24);
}

}  // namespace

extern "C" mz_ulong mz_crc32(mz_ulong crc, const unsigned char* ptr, size_t buf_len) {
  std::uint32_t c = static_cast<std::uint32_t>(crc) ^ 0xFFFFFFFFU;
  if (buf_len != 0) {
    const auto& t = tables().slice;
    while (buf_len >= 8) {
      const std::uint32_t lo = c ^ load_le32(ptr);
      const std::uint32_t hi = load_le32(ptr + 4);
      c = t[7][lo & 0xFFU] ^ t[6][(lo >> 8) & 0xFFU] ^ t[5][(lo >> 16) & 0xFFU] ^ t[4][lo >> 24] ^ t[3][hi & 0xFFU] ^
          t[2][(hi >> 8) & 0xFFU] ^ t[1][(hi >> 16) & 0xFFU] ^ t[0][hi >> 24];
      ptr += 8;
      buf_len -= 8;
    }
    while (buf_len != 0) {
      c = (c >> 8) ^ t[0][(c ^ *ptr) & 0xFFU];
      ++ptr;
      --buf_len;
    }
  }
  return ~c;
}
