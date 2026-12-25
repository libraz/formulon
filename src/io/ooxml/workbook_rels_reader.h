//
// `xl/_rels/workbook.xml.rels` reader. Walks the workbook-level
// relationship file once and returns an aggregated lookup keyed by
// relationship id (worksheet, sharedStrings, styles, pivot cache,
// external link). Unrecognised relationship types are captured
// verbatim so the writer can re-emit them and keep the matching
// `<Override>`-listed part reachable in the package graph.
//
// Internal helper for the OOXML reader. Not exposed beyond `src/io/`.

#ifndef FORMULON_IO_OOXML_WORKBOOK_RELS_READER_H_
#define FORMULON_IO_OOXML_WORKBOOK_RELS_READER_H_

#include <string>
#include <string_view>
#include <unordered_map>
#include <vector>

#include "io/ooxml/rels_walker.h"
#include "io/zip_reader.h"
#include "unknown_relationship.h"
#include "utils/error.h"
#include "utils/expected.h"

namespace formulon {
namespace io {
namespace ooxml {

/// Aggregated workbook-relationship lookup: per-sheet `rId -> target` map
/// plus optional targets for the `sharedStrings` and `styles` parts. An
/// empty `sst` / `styles` path means "no such relationship", which is
/// legal — the package can omit either part. An External target of any of
/// these types reads as a part the package does not carry.
///
/// `pivot_cache_definitions_by_rid` carries the target of every
/// `<Relationship Type=".../pivotCacheDefinition">` entry, keyed by
/// relationship id. The workbook's `<pivotCaches>` element joins each
/// `cacheId` to its definition part through this map.
struct WorkbookRels {
  struct SheetTarget : PartTarget {
    std::string relationship_type;
  };
  std::unordered_map<std::string, SheetTarget> sheet_targets;
  PartTarget sst;
  PartTarget styles;
  /// Parts the reader leaves out because Excel rebuilds them and neither writer writes them: the calculation
  /// chain, which only orders recalculation, and the volatile dependencies of RTD and CUBE formulas.
  std::vector<PartTarget> rebuilt_parts;
  std::unordered_map<std::string, PartTarget> pivot_cache_definitions_by_rid;
  std::unordered_map<std::string, PartTarget> external_links_by_rid;
  // Relationship entries with Type URIs we don't recognise (theme,
  // vbaProject, customXml, ...). Captured verbatim so the
  // writer can re-emit them, keeping passthrough-listed parts reachable
  // in the package graph.
  std::vector<UnknownRelationship> unknown_rels;
};

/// Loads `<workbook_dir>/_rels/<workbook_filename>.rels` (Excel always
/// emits this; absence is treated as a broken package) and returns the
/// aggregated relationship lookup. Each in-package target is resolved
/// against the workbook directory, with Zip-Slip path-traversal
/// hardening applied; an External one is kept as written.
Expected<WorkbookRels, Error> load_workbook_rels(const ZipReader& zip, std::string_view workbook_path);

}  // namespace ooxml
}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_OOXML_WORKBOOK_RELS_READER_H_
