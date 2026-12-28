//
// The pivot parts of an .xlsx package: the pivot table parts each sheet
// relates, the workbook's pivot caches, and the parts of a pivot that is
// left unmodelled and passed through.
//
// Internal helper for the OOXML reader. Not exposed beyond `src/io/`.

#ifndef FORMULON_IO_OOXML_PIVOT_PARTS_READER_H_
#define FORMULON_IO_OOXML_PIVOT_PARTS_READER_H_

#include <cstddef>
#include <optional>
#include <string>
#include <unordered_set>
#include <vector>

#include "io/ooxml/rels_walker.h"
#include "io/ooxml/workbook_rels_reader.h"
#include "io/package_diagnostics.h"
#include "io/zip_reader.h"
#include "passthrough_part.h"
#include "pivot/pivot_table.h"
#include "pugixml.hpp"
#include "unknown_relationship.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace ooxml {

/// A pivot table part a sheet relates, attached once the caches are read.
struct PendingPivotTable {
  std::size_t sheet = 0;
  UnknownRelationship rel;
  /// The table, or empty when the part's content could not be read.
  std::optional<pivot::PivotTable> table;
  /// For an unread table: the cache definition its own rels name, which is then left unmodelled too.
  ooxml::PartTarget definition;
};

/// Pivot tables anchored on this sheet, read now and attached after the
/// workbook-level caches. A table whose content cannot be read is queued
/// without a model, naming the cache it would have drawn from.
Expected<void, Error> QueueSheetPivotTables(ZipReader& zip, const pugi::xml_document& sheet_rels_doc,
                                            const std::string& sheet_dir, const std::string& sheet_head, std::size_t i,
                                            std::vector<PendingPivotTable>& pending_pivots,
                                            ReadDiagnostics* diagnostics);

/// Loads the workbook's `<pivotCaches>` (definition and records parts) into `wb`
/// and queues caches named only from an extension as plain unknown relationships.
/// A cache whose content cannot be read, or that an unread pivot table draws
/// from, is left unmodelled: its parts pass through, its relationship stays a
/// plain one and its entry is kept on `wb` for the writer to list again. The
/// paths of its definition and records parts are added to `group_parts`.
Expected<void, Error> ReadPivotCaches(ZipReader& zip, const pugi::xml_node& wb_root, ooxml::WorkbookRels& wb_rels,
                                      const std::string& workbook_path, Workbook& wb,
                                      std::unordered_set<std::string>& consumed_parts,
                                      const std::vector<PendingPivotTable>& pending_pivots,
                                      std::unordered_set<std::string>& group_parts, ReadDiagnostics& diagnostics);

/// Attaches each queued pivot table whose cache is not left unmodelled to its
/// sheet, consuming its part and rels. Any other table stays passthrough, its
/// sheet relationship kept as a plain one; one drawing from an unmodelled
/// cache in `group_parts` joins that group there.
void AttachPivotTables(ZipReader& zip, Workbook& wb, std::vector<PendingPivotTable>& pending_pivots,
                       std::unordered_set<std::string>& consumed_parts, std::unordered_set<std::string>& group_parts,
                       ReadDiagnostics& diagnostics);

/// Tags each part of an unmodelled pivot group, the relationships part of each included.
void MarkUnmodelledPivotParts(const std::unordered_set<std::string>& group_parts, std::vector<PassthroughPart>& parts);

}  // namespace ooxml
}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_OOXML_PIVOT_PARTS_READER_H_
