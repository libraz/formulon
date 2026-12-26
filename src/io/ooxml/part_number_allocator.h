//
// Numbers the generated parts of one save clear of the parts it writes
// verbatim. A kept part keeps its path, since other kept parts' relationships
// name it; a generated part whose preferred number a kept part holds takes the
// next number whose every path is free. Paths compare with ASCII case
// folded, as OPC compares part names. Shared by the xlsx and xlsb writers.

#ifndef FORMULON_IO_OOXML_PART_NUMBER_ALLOCATOR_H_
#define FORMULON_IO_OOXML_PART_NUMBER_ALLOCATOR_H_

#include <cstdint>
#include <string>
#include <string_view>
#include <unordered_set>
#include <vector>

#include "utils/strings.h"

namespace formulon {
namespace io {

/// The key two part names share when OPC takes them for one part: the name with ASCII case folded.
inline std::string part_name_key(std::string_view path) {
  return strings::to_ascii_lower(path);
}

class PartNumberAllocator {
 public:
  /// Records a path the save writes verbatim.
  void hold(std::string_view path) { taken_.insert(part_name_key(path)); }

  /// True when a held part or an earlier claim has `path`.
  bool holds(std::string_view path) const { return taken_.count(part_name_key(path)) != 0U; }

  /// Returns `preferred` when every path of `family(preferred)` is free, else the lowest higher number whose family
  /// is; that family is then taken. `family(n)` returns every path of number `n` (a part and its rels, or a set of
  /// sibling parts), including ones this save may not write, so the number never depends on later planning.
  template <typename Family>
  std::uint32_t claim(std::uint32_t preferred, Family&& family) {
    std::uint32_t n = preferred;
    std::vector<std::string> paths = family(n);
    while (!all_free(paths)) {
      paths = family(++n);
    }
    for (const std::string& path : paths) {
      hold(path);
    }
    return n;
  }

 private:
  bool all_free(const std::vector<std::string>& paths) const {
    for (const std::string& path : paths) {
      if (holds(path)) {
        return false;
      }
    }
    return true;
  }

  std::unordered_set<std::string> taken_;
};

}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_OOXML_PART_NUMBER_ALLOCATOR_H_
