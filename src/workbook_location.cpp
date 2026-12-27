//
// The workbook's own location for `Workbook`: its file name and folder, and the current folder Mac Excel
// reports for a book saved in its sandbox.

#include <cstddef>
#include <mutex>
#include <optional>
#include <string>
#include <string_view>
#include <utility>

#include "eval/recalc_engine.h"
#include "hyperlink_address.h"
#include "parser/parser_detail.h"
#include "sheet.h"
#include "sheet_name.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/resource_budget.h"
#include "utils/status_macros.h"
#include "utils/strings.h"
#include "workbook.h"

namespace formulon {

// The Mac Excel sandbox root a book folder may lie under.
constexpr std::string_view kMacExcelContainerData = "/Library/Containers/com.microsoft.Excel/Data";

std::optional<std::string> app_current_directory(const std::optional<WorkbookLocation>& location) {
  if (!location || !location->directory) {
    return std::nullopt;
  }
  const std::string& folder = *location->directory;
  const std::size_t at = folder.find(kMacExcelContainerData);
  if (at == std::string::npos) {
    return std::nullopt;
  }
  const std::size_t end = at + kMacExcelContainerData.size();
  if (end != folder.size() && folder[end] != '/') {
    return std::nullopt;
  }
  return folder.substr(0, end) + "/Documents";
}

namespace {

using parser::detail::IsPathSeparator;

// Excel's limit on a file name.
// @limit: excel
constexpr std::size_t kMaxFileNameBytes = 218;
// The engine's bound on `directory/file_name`, not a platform limit.
// @limit: engine
constexpr std::size_t kMaxLocationPathBytes = 1024;

Expected<void, Error> CheckFileName(std::string_view name, bool linked_book) {
  const auto refuse = [name](const char* reason) {
    return make_error(FormulonErrorCode::kInvalidArgument, std::string(reason),
                      "file_name=\"" + std::string(name) + "\"");
  };
  if (name.empty()) {
    return refuse("file_name is empty");
  }
  if (!parser::detail::HasWorkbookExtension(name)) {
    return refuse("file_name has no workbook extension");
  }
  if (name.find_first_of(std::string_view("[]:/\\?*\0", 8)) != std::string_view::npos) {
    return refuse("file_name holds a forbidden character");
  }
  if (!sheet_names::valid_utf8(name)) {
    return refuse("file_name is not valid UTF-8");
  }
  if (name.size() > kMaxFileNameBytes) {
    return refuse("file_name is longer than 218 bytes");
  }
  if (linked_book) {
    return refuse("file_name is the book of an external link");
  }
  return Expected<void, Error>::Ok();
}

// `dir` in the canonical form `WorkbookLocation` documents: `/a/b`, `C:/a`
// or `//server/share/a`, with no trailing separator except at a root.
Expected<std::string, Error> CanonicalDirectory(std::string_view dir) {
  const auto refuse = [dir](const char* reason) {
    return make_error(FormulonErrorCode::kInvalidArgument, std::string(reason),
                      "directory=\"" + std::string(dir) + "\"");
  };
  if (dir.empty()) {
    return refuse("directory is empty");
  }
  if (dir.find_first_of(std::string_view("[]\0", 3)) != std::string_view::npos) {
    return refuse("directory holds a forbidden character");
  }
  if (!sheet_names::valid_utf8(dir)) {
    return refuse("directory is not valid UTF-8");
  }
  std::string out;
  std::string_view rest;
  bool unc = false;
  if (dir.size() >= 2 && ((dir[0] == '/' && dir[1] == '/') || (dir[0] == '\\' && dir[1] == '\\'))) {
    unc = true;
    out = "/";
    rest = dir.substr(2);
  } else if (dir.size() >= 2 && strings::is_ascii_alpha(dir[0]) && dir[1] == ':') {
    if (dir.size() == 2 || !IsPathSeparator(dir[2])) {
      return refuse("directory names a drive without a root");
    }
    out.push_back(strings::ascii_to_upper(dir[0]));
    out.push_back(':');
    rest = dir.substr(3);
  } else if (dir[0] == '/') {
    rest = dir.substr(1);
  } else {
    return refuse("directory is not absolute");
  }
  // A backslash is a literal character in a POSIX directory.
  const bool posix = !unc && out.empty();
  const auto is_separator = [posix](char c) { return c == '/' || (!posix && c == '\\'); };
  if (!rest.empty() && is_separator(rest.back())) {
    rest.remove_suffix(1);
  }
  std::size_t segments = 0;
  std::size_t start = 0;
  for (std::size_t i = 0; !rest.empty() && i <= rest.size(); ++i) {
    if (i != rest.size() && !is_separator(rest[i])) {
      continue;
    }
    const std::string_view segment = rest.substr(start, i - start);
    if (segment.empty()) {
      return refuse("directory has an empty segment");
    }
    if (segment == "." || segment == "..") {
      return refuse("directory has a . or .. segment");
    }
    out.push_back('/');
    out.append(segment);
    ++segments;
    start = i + 1;
  }
  if (unc && segments < 2) {
    return refuse("directory is a UNC path with no share");
  }
  if (segments == 0) {
    out.push_back('/');
  }
  return out;
}

}  // namespace

const std::string& Workbook::file_name() const noexcept {
  static const std::string kUnset;
  return location_ ? location_->file_name : kUnset;
}

Expected<void, Error> Workbook::set_location(std::optional<WorkbookLocation> new_location) {
  if (new_location && new_location->directory) {
    ASSIGN_OR_RETURN(std::string directory, CanonicalDirectory(*new_location->directory));
    const std::size_t path_bytes = directory.size() + 1 + new_location->file_name.size();
    if (path_bytes > kMaxLocationPathBytes) {
      return make_error(FormulonErrorCode::kSecurityResourceLimit, "directory and file_name together exceed 1024 bytes",
                        limit_context("location_path", path_bytes, kMaxLocationPathBytes));
    }
    new_location->directory = std::move(directory);
  }
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  if (new_location) {
    RETURN_IF_ERROR(CheckFileName(new_location->file_name, links_book_named(new_location->file_name)));
  }
  const bool had_directory = location_ && location_->directory;
  location_ = std::move(new_location);
  if (!had_directory && location_ && location_->directory) {
    // A relative local target anchors on the first folder the book gets.
    for (Sheet& sheet : sheets_) {
      for (Hyperlink& link : sheet.mutable_hyperlinks()) {
        if (std::optional<std::string> resolved = resolve_relative_target(link.target, *location_->directory)) {
          link.target = std::move(*resolved);
        }
      }
    }
  }
  return Expected<void, Error>::Ok();
}

}  // namespace formulon
