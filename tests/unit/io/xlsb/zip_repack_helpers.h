#pragma once

#include <cstdint>
#include <map>
#include <string>
#include <vector>

#include "support/roundtrip_symmetry.h"

namespace formulon::io::xlsb {

/// Re-zips `src` with the entries named in `replaced` swapped for new bytes.
inline std::vector<std::uint8_t> RepackWithEntries(const std::vector<std::uint8_t>& src,
                                                   const std::map<std::string, std::vector<std::uint8_t>>& replaced) {
  std::map<std::string, std::string> parts;
  for (const auto& [name, bytes] : replaced) {
    parts.emplace(name, std::string(bytes.begin(), bytes.end()));
  }
  return formulon::test::replace_parts(formulon::test::span_of(src), parts);
}

inline std::vector<std::uint8_t> ReadFixtureFile(const std::string& path) {
  return formulon::test::read_file_bytes(path);
}

}  // namespace formulon::io::xlsb
