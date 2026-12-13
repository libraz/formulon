//
// The folder a saved workbook records as its own location: `x15ac:absPath`
// in `xl/workbook.xml`, `BrtAbsPath15` in `xl/workbook.bin`.

#ifndef FORMULON_IO_ABS_PATH_H_
#define FORMULON_IO_ABS_PATH_H_

#include <algorithm>
#include <string>

#include "workbook.h"

namespace formulon {
namespace io {

/// The location's folder with a trailing separator, `\` throughout for a
/// drive (`C:/a`) or UNC (`//server/share/a`) folder and `/` for a POSIX one;
/// empty when the location has no folder.
inline std::string abs_path_text(const Workbook& wb) {
  if (!wb.location() || !wb.location()->directory) {
    return {};
  }
  std::string url = *wb.location()->directory;
  const bool windows = url.size() >= 2U && (url[1] == ':' || (url[0] == '/' && url[1] == '/'));
  const char separator = windows ? '\\' : '/';
  if (windows) {
    std::replace(url.begin(), url.end(), '/', '\\');
  }
  if (url.back() != separator) {
    url.push_back(separator);
  }
  return url;
}

}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_ABS_PATH_H_
