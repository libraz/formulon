//
// Package-part helpers and worksheet-part reads shared by the OOXML reader's
// translation units.
//
// Internal helper for the OOXML reader. Not exposed beyond `src/io/`.

#ifndef FORMULON_IO_OOXML_READER_INTERNAL_H_
#define FORMULON_IO_OOXML_READER_INTERNAL_H_

#include <cstddef>
#include <cstdint>
#include <deque>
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
class Workbook;
struct PassthroughPart;
struct TableMetadata;

namespace io {

struct ReadDiagnostics;
struct SheetReadContext;

namespace ooxml {
struct PendingPivotTable;
}  // namespace ooxml

/// Context head of the OOXML reader's errors.
inline constexpr const char* kReaderContext = "context=ooxml_reader";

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

/// Reads an opaque sheet's cached state: a chartsheet's drawing link, or a macrosheet's cached cell values.
/// The raw part stays unconsumed so it flows into passthrough.
Expected<void, Error> ReadOpaqueSheet(ZipReader& zip, Workbook& wb, std::size_t i, const ooxml::PartTarget& sheet_part,
                                      SheetReadContext& sheet_ctx, std::deque<std::string>& result_text_storage,
                                      ReadDiagnostics& diagnostics);

/// Reads one ordinary worksheet part: cells (DOM or SAX by `sax_threshold`), non-cell metadata, then its
/// relationship-linked parts.
Expected<void, Error> ReadWorksheetPart(ZipReader& zip, Workbook& wb, std::size_t i,
                                        const ooxml::PartTarget& sheet_part, std::size_t sax_threshold,
                                        SheetReadContext& sheet_ctx, std::deque<std::string>& result_text_storage,
                                        ReadDiagnostics& diagnostics, std::unordered_set<std::string>& consumed_parts,
                                        std::vector<PassthroughPart>& extra_passthrough_parts,
                                        std::vector<TableMetadata>& tables_metadata,
                                        std::vector<ooxml::PendingPivotTable>& pending_pivots);

}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_OOXML_READER_INTERNAL_H_
