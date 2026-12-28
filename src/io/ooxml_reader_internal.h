//
// Package-part helpers shared by the OOXML reader's translation units.
//
// Internal helper for the OOXML reader. Not exposed beyond `src/io/`.

#ifndef FORMULON_IO_OOXML_READER_INTERNAL_H_
#define FORMULON_IO_OOXML_READER_INTERNAL_H_

#include <cstdint>
#include <string>
#include <string_view>
#include <unordered_set>
#include <utility>
#include <vector>

#include "io/ooxml/rels_walker.h"
#include "io/zip_reader.h"
#include "utils/error.h"
#include "utils/expected.h"

namespace formulon {
namespace io {

/// Marks `path` consumed when the archive carries it, so it does not surface as
/// an unknown part.
inline void ConsumeIfPresent(const ZipReader& zip, std::string_view path,
                             std::unordered_set<std::string>& consumed_parts) {
  if (zip.has_entry(path)) {
    consumed_parts.emplace(path);
  }
}

/// Reads `target`'s part from `zip`, failing with `code` / `message` and a context of
/// `<context_head> <path_key>=<path>` when the package does not carry it.
inline Expected<std::vector<std::uint8_t>, Error> ReadRequiredPart(const ZipReader& zip,
                                                                   const ooxml::PartTarget& target,
                                                                   FormulonErrorCode code, const char* message,
                                                                   std::string_view context_head,
                                                                   std::string_view path_key) {
  if (!ooxml::has_part(zip, target)) {
    std::string ctx(context_head);
    ctx.append(" ").append(path_key).append("=").append(target.path);
    return make_error(code, message, std::move(ctx));
  }
  return zip.read_entry(target.path);
}

}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_OOXML_READER_INTERNAL_H_
