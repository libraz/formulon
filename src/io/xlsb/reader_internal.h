// Declarations shared between the XLSB reader's package pipeline
// (`reader.cpp`), its external-link loading (`reader_external_links.cpp`) and
// its pivot-part loading (`reader_pivot_parts.cpp`).

#ifndef FORMULON_IO_XLSB_READER_INTERNAL_H_
#define FORMULON_IO_XLSB_READER_INTERNAL_H_

#include <cstddef>
#include <cstdint>
#include <string>
#include <unordered_map>
#include <unordered_set>
#include <vector>

#include "io/package_diagnostics.h"
#include "io/rich_value_errors.h"
#include "io/xlsb/ptg_reader.h"
#include "io/xlsb/workbook_bin_reader.h"
#include "io/zip_reader.h"
#include "passthrough_part.h"
#include "unknown_relationship.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace reader_detail {

/// Renumbers the external books by first appearance in the `BrtExternSheet` list; books no entry
/// names follow in stored order. `books` and `ranges` are rewritten to the same new numbers.
void NumberExternalBooksByFirstUse(std::vector<XlsbSupBook>& books, std::vector<XlsbSheetRange>& ranges);

/// Loads every external link part the supporting-book list names, in `[N]` order, into `wb`.
void LoadExternalLinkParts(const ZipReader& zip, Workbook& wb, const std::vector<XlsbSupBook>& books);

/// Projects the loaded external links onto the two name tables `decode_ptgs` consults.
XlsbExternalBooks CollectExternalBookTables(const Workbook& wb);

/// Links a retained passthrough part's package path to the specific model
/// object `PassthroughPart::model_fingerprint` must track for it. Built
/// while pivot parts and styles load below; applied once, by the
/// passthrough capture sweep, to tag each `PassthroughPart` as it is
/// created (see `io/xlsb/retained_part_fingerprint.h`).
struct RetainedPartOriginTag {
  PassthroughPart::RetainedOrigin origin = PassthroughPart::RetainedOrigin::kNone;
  std::size_t sheet_index = 0;
  std::size_t pivot_index = 0;
  std::uint32_t cache_id = 0;
};

/// Package path -> `RetainedPartOriginTag`. The path index rides on the
/// `string -> uint32_t` hash map the pivot-cache loader already uses, and
/// the tags live beside it; a later `set` for the same path replaces the tag.
struct RetainedPartOrigins {
  std::unordered_map<std::string, std::uint32_t> index;
  std::vector<RetainedPartOriginTag> tags;

  void set(const std::string& path, const RetainedPartOriginTag& tag) {
    const auto [it, inserted] = index.emplace(path, static_cast<std::uint32_t>(tags.size()));
    if (inserted) {
      tags.push_back(tag);
    } else {
      tags[it->second] = tag;
    }
  }

  const RetainedPartOriginTag* find(const std::string& path) const {
    const auto it = index.find(path);
    return it == index.end() ? nullptr : &tags[it->second];
  }
};

/// Decodes every pivot cache and table into `wb`, consuming the relationships of the modelled groups and
/// recording in `origins` what each retained pivot part fingerprints against.
void LoadPivotParts(const ZipReader& zip, Workbook& wb, std::vector<UnknownRelationship>& book_rels,
                    std::unordered_set<std::string>& consumed_parts, RetainedPartOrigins& origins,
                    const std::vector<DeferredSpillAnchor>& deferred_spill_anchors, ReadDiagnostics* diagnostics);

}  // namespace reader_detail
}  // namespace xlsb
}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_XLSB_READER_INTERNAL_H_
