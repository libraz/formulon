// Declarations shared between the XLSB reader's package pipeline
// (`reader.cpp`), its per-sheet related parts (`reader_sheet_parts.cpp`), its
// external-link loading (`reader_external_links.cpp`) and its pivot-part
// loading (`reader_pivot_parts.cpp`).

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
namespace detail {
struct ContentTypesView;
}  // namespace detail

namespace reader_detail {

/// Renumbers the external books by first appearance in the `BrtExternSheet` list; books no entry
/// names follow in stored order. `books` and `ranges` are rewritten to the same new numbers.
void NumberExternalBooksByFirstUse(std::vector<XlsbSupBook>& books, std::vector<XlsbSheetRange>& ranges);

/// The link number of each `[N]` a chart part of an `.xlsb` spells, indexed by N, the 1-based place of the book in the
/// supporting-book list, this workbook's own entry (link number 0) included. Empty when the two numbers never differ.
std::vector<std::uint32_t> ChartBookNumbers(const std::vector<XlsbSupBook>& books);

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
  bool names_workbook_records = false;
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
/// recording in `origins` what each retained pivot part fingerprints against. `names` is the workbook's name table.
void LoadPivotParts(const ZipReader& zip, Workbook& wb, const std::vector<XlsbName>& names,
                    std::vector<UnknownRelationship>& book_rels, std::unordered_set<std::string>& consumed_parts,
                    RetainedPartOrigins& origins, const std::vector<DeferredSpillAnchor>& deferred_spill_anchors,
                    ReadDiagnostics* diagnostics);

/// Moves a sheet's drawing from the retained tail record and its unknown
/// relationship onto `Sheet::drawing_rel_target`, which makes it editable as
/// an OOXML drawing is. A drawing that does not meet every condition stays
/// retained as before and is logged; the drawing part and everything it
/// reaches stay passthrough either way.
void LiftSheetDrawing(Sheet& sheet, std::size_t sheet_index, const detail::ContentTypesView& ct_view,
                      const ZipReader& zip);

/// Moves a sheet's notes, their VML drawing and its threads from the retained
/// BrtLegacyDrawing record and relationships into the model, as the xlsx
/// reader holds them, and so the form controls such a drawing holds on a sheet
/// without notes. The VML part stays passthrough, as it does for xlsx. A sheet
/// whose parts do not resolve one to one stays retained and is logged.
Expected<void, Error> LiftSheetNotes(Sheet& sheet, std::size_t sheet_index, const ZipReader& zip,
                                     const std::vector<FontRecord>& fonts,
                                     std::unordered_set<std::string>& consumed_parts, ReadDiagnostics& diagnostics);

/// Applies a chartsheet part's drawing, tab colour and protection to its sheet.
Expected<void, Error> LoadChartsheetPart(const ZipReader& zip, const std::string& sheet_path, Sheet& sheet);

/// Loads a sheet's relationships, resolves its hyperlinks and keeps the relationships on the sheet.
Expected<void, Error> LoadSheetRels(const ZipReader& zip, const std::string& sheet_path, Sheet& sheet,
                                    std::unordered_set<std::string>& consumed_parts);

}  // namespace reader_detail
}  // namespace xlsb
}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_XLSB_READER_INTERNAL_H_
