//
// Absolute local paths split at their root: a POSIX `/`, a drive letter, or a
// UNC `server/share`. Shared by hyperlink targets and external-link targets,
// which spell the same three roots.

#ifndef FORMULON_LOCAL_PATH_H_
#define FORMULON_LOCAL_PATH_H_

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <vector>

#include "utils/strings.h"

namespace formulon {
namespace local_path {

enum class RootKind : std::uint8_t { kPosix, kDrive, kUnc };

/// An absolute local path: the root (empty for POSIX, the drive letter, or
/// `server/share`) and the segments below it.
struct LocalPath {
  RootKind kind = RootKind::kPosix;
  std::string root;
  std::vector<std::string> segments;
};

inline bool is_separator(char c) {
  return c == '/' || c == '\\';
}

/// Whether `text` opens with a drive letter and a separator (`C:\`, `C:/`).
inline bool is_drive_path(std::string_view text) {
  return text.size() >= 3U && strings::is_ascii_alpha(text[0]) && text[1] == ':' && is_separator(text[2]);
}

/// Appends the non-empty pieces of `text` split at `/`, and at `\` too when
/// `backslash` is set.
inline void split_segments(std::string_view text, bool backslash, std::vector<std::string>& out) {
  std::size_t start = 0;
  for (std::size_t i = 0; i <= text.size(); ++i) {
    if (i == text.size() || text[i] == '/' || (backslash && text[i] == '\\')) {
      if (i > start) {
        out.emplace_back(text.substr(start, i - start));
      }
      start = i + 1U;
    }
  }
}

/// `path` without a scheme: `/a/b`, `C:\a` / `C:/a`, `\\server\share\a` or
/// `//server/share/a`. `\` separates only in the drive and UNC forms.
inline std::optional<LocalPath> parse_plain_path(std::string_view path) {
  LocalPath out;
  if (path.size() >= 2U && ((path[0] == '/' && path[1] == '/') || (path[0] == '\\' && path[1] == '\\'))) {
    std::vector<std::string> pieces;
    split_segments(path.substr(2), /*backslash=*/true, pieces);
    if (pieces.size() < 2U) {
      return std::nullopt;
    }
    out.kind = RootKind::kUnc;
    out.root = pieces[0] + "/" + pieces[1];
    out.segments.assign(pieces.begin() + 2, pieces.end());
    return out;
  }
  if (is_drive_path(path)) {
    out.kind = RootKind::kDrive;
    out.root = std::string(1, path[0]);
    split_segments(path.substr(3), /*backslash=*/true, out.segments);
    return out;
  }
  if (!path.empty() && path[0] == '/') {
    split_segments(path.substr(1), /*backslash=*/false, out.segments);
    return out;
  }
  return std::nullopt;
}

}  // namespace local_path
}  // namespace formulon

#endif  // FORMULON_LOCAL_PATH_H_
