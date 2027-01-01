//
// Reads the pivot table parts and pivot caches of an .xlsx package. A cache
// or table whose own content cannot be read is left unmodelled, together
// with whatever draws from it, so the parts pass through unchanged.

#include "io/ooxml/pivot_parts_reader.h"

#include <cstddef>
#include <cstdint>
#include <memory>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_set>
#include <utility>
#include <vector>

#include "io/ooxml/package_validator.h"
#include "io/ooxml/pivot_target_reader.h"
#include "io/ooxml/sheet_aux_rels_reader.h"
#include "io/ooxml_defs.h"
#include "io/ooxml_reader_internal.h"
#include "io/pivot_cache_reader.h"
#include "io/pivot_table_reader.h"
#include "io/xml_utils.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_table.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "utils/index_sort.h"
#include "utils/resource_budget.h"
#include "utils/status_macros.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace ooxml {
namespace {

/// True for an error a pivot part reader returns for the part's own content, which leaves the pivot unmodelled
/// rather than failing the load. Package-layer errors and resource limits are not among them.
bool IsPivotContentError(const Error& error) {
  return error.code == FormulonErrorCode::kIoXmlParse || error.code == FormulonErrorCode::kIoContentTypeInvalid ||
         error.code == FormulonErrorCode::kIoSheetCorrupt;
}

constexpr std::string_view kXlsxFormat = "xlsx";

}  // namespace

Expected<void, Error> QueueSheetPivotTables(ZipReader& zip, const pugi::xml_document& sheet_rels_doc,
                                            const std::string& sheet_dir, const std::string& sheet_head, std::size_t i,
                                            std::vector<PendingPivotTable>& pending_pivots,
                                            ReadDiagnostics* diagnostics) {
  ASSIGN_OR_RETURN(auto pivot_rels, ooxml::collect_sheet_pivot_table_rels(sheet_rels_doc, sheet_dir));
  for (UnknownRelationship& rel : pivot_rels) {
    ASSIGN_OR_RETURN(auto pt_bytes,
                     ReadRequiredPart(zip, ooxml::PartTarget{rel.target, rel.target_external},
                                      FormulonErrorCode::kIoRelationshipBroken,
                                      "pivotTable: rel target missing from package", sheet_head, "pivot_table_path"));
    PendingPivotTable pending;
    pending.sheet = i;
    auto pt = read_pivot_table_definition(pt_bytes);
    if (pt) {
      pending.table = std::move(pt.value());
    } else if (IsPivotContentError(pt.error())) {
      log_pivot_part_skipped(kXlsxFormat, rel.target, pt.error().message(), diagnostics);
      ASSIGN_OR_RETURN(pending.definition, ooxml::load_pivot_table_cache_definition_target(zip, rel.target));
    } else {
      return std::move(pt.error());
    }
    pending.rel = std::move(rel);
    pending_pivots.push_back(std::move(pending));
  }
  return Expected<void, Error>::Ok();
}

Expected<void, Error> ReadPivotCaches(ZipReader& zip, const pugi::xml_node& wb_root, ooxml::WorkbookRels& wb_rels,
                                      const std::string& workbook_path, Workbook& wb,
                                      std::unordered_set<std::string>& consumed_parts,
                                      const std::vector<PendingPivotTable>& pending_pivots,
                                      std::unordered_set<std::string>& group_parts, ReadDiagnostics& diagnostics) {
  std::unordered_set<std::string> refused;
  for (const PendingPivotTable& pending : pending_pivots) {
    if (!pending.table.has_value() && !pending.definition.path.empty() && !pending.definition.external) {
      refused.insert(pending.definition.path);
    }
  }
  pugi::xml_node pivot_caches_node = wb_root.child("pivotCaches");
  std::unordered_set<std::string> modelled_cache_rids;
  std::vector<Workbook::UnmodelledPivotCache> unmodelled;
  for (pugi::xml_node pc = pivot_caches_node.child("pivotCache"); pc; pc = pc.next_sibling("pivotCache")) {
    const std::uint32_t cache_id = parse_xml_u32_attr(pc.attribute("cacheId"), 0U);
    // Accept both "r:id" (Office-namespaced) and bare "id" — same
    // forgiveness as the sheet relationship walk above.
    std::string rid = ooxml::relationship_ref_id(pc);
    if (rid.empty()) {
      return make_error(FormulonErrorCode::kIoRelationshipBroken, "workbook.xml: <pivotCache> missing r:id attribute",
                        "context=ooxml_reader part=" + workbook_path);
    }
    auto def_it = wb_rels.pivot_cache_definitions_by_rid.find(rid);
    if (def_it == wb_rels.pivot_cache_definitions_by_rid.end()) {
      std::string ctx("context=ooxml_reader part=");
      ctx.append(workbook_path);
      ctx.append(" rid=");
      ctx.append(rid);
      return make_error(FormulonErrorCode::kIoRelationshipBroken,
                        "workbook.xml: <pivotCache> r:id has no matching workbook relationship", std::move(ctx));
    }
    const std::string& definition_path = def_it->second.path;
    const std::string cache_head = "context=ooxml_reader cache_id=" + std::to_string(cache_id);
    ASSIGN_OR_RETURN(auto def_bytes, ReadRequiredPart(zip, def_it->second, FormulonErrorCode::kIoRelationshipBroken,
                                                      "pivotCacheDefinition: rel target missing from package",
                                                      cache_head, "definition_path"));
    ASSIGN_OR_RETURN(const ooxml::PartTarget records, ooxml::load_pivot_cache_records_target(zip, definition_path));
    const std::string& records_path = records.path;
    std::vector<std::uint8_t> rec_bytes;
    if (!records_path.empty()) {
      ASSIGN_OR_RETURN(rec_bytes, ReadRequiredPart(zip, records, FormulonErrorCode::kIoRelationshipBroken,
                                                   "pivotCacheRecords: rel target missing from package", cache_head,
                                                   "records_path"));
    }
    // A content error in the definition leaves the cache unmodelled, one in the records keeps the records part as
    // read; every other error fails the load.
    std::string skipped;
    std::optional<pivot::PivotCache> cache;
    if (refused.count(definition_path) != 0U) {
      skipped = "a pivot table drawing from the cache could not be read";
    } else if (auto read = read_pivot_cache_definition(def_bytes, wb.date1904()); !read) {
      if (!IsPivotContentError(read.error())) {
        return std::move(read.error());
      }
      skipped = read.error().message();
    } else {
      cache = std::move(read.value());
      if (!records_path.empty()) {
        if (auto rec_status =
                read_pivot_cache_records(std::move(rec_bytes), *cache, kMaxPivotCacheRecordCells, wb.date1904());
            !rec_status) {
          if (!IsPivotContentError(rec_status.error())) {
            return std::move(rec_status.error());
          }
          log_pivot_part_skipped(kXlsxFormat, records_path, rec_status.error().message(), &diagnostics);
          // The read parsed the part in place, so the part as stored is read again.
          ASSIGN_OR_RETURN(rec_bytes, ReadRequiredPart(zip, records, FormulonErrorCode::kIoRelationshipBroken,
                                                       "pivotCacheRecords: rel target missing from package", cache_head,
                                                       "records_path"));
          keep_unread_pivot_cache_records(def_bytes, std::string(rec_bytes.begin(), rec_bytes.end()), *cache);
        }
      }
    }
    if (!cache.has_value()) {
      log_pivot_part_skipped(kXlsxFormat, definition_path, skipped, &diagnostics);
      unmodelled.push_back(Workbook::UnmodelledPivotCache{cache_id, rid});
      group_parts.insert(definition_path);
      if (!records_path.empty()) {
        group_parts.insert(records_path);
      }
      continue;
    }
    modelled_cache_rids.insert(rid);
    cache->set_cache_id(cache_id);
    consumed_parts.insert(definition_path);
    if (!records_path.empty()) {
      consumed_parts.insert(records_path);
    }
    // The cache definition may carry its own rels file (it does when
    // there's a records part); mark it consumed so it does not surface
    // as an unknown part.
    const std::string def_rels_path = ooxml::rels_path_for_part(definition_path);
    ConsumeIfPresent(zip, def_rels_path, consumed_parts);

    wb.add_pivot_cache(std::make_unique<pivot::PivotCache>(std::move(*cache)));
  }
  wb.set_unmodelled_pivot_caches(std::move(unmodelled));
  // A cache named only from an extension (a timeline's cache, say), or one
  // left unmodelled, is not modelled: its parts pass through, and its
  // relationship stays a plain one so its `r:id` is remapped to it on save.
  {
    std::vector<UnknownRelationship> unlisted;
    for (const auto& [rid, definition] : wb_rels.pivot_cache_definitions_by_rid) {
      if (modelled_cache_rids.count(rid) != 0U) {
        continue;
      }
      UnknownRelationship entry;
      entry.id = rid;
      entry.type.assign(kRelPivotCacheDefinition);
      entry.target = definition.path;
      entry.target_external = definition.external;
      unlisted.push_back(std::move(entry));
    }
    // The map is unordered; the relationship order on save must not be.
    sort_by_index(unlisted, [](const UnknownRelationship& a, const UnknownRelationship& b) { return a.id < b.id; });
    for (UnknownRelationship& entry : unlisted) {
      wb_rels.unknown_rels.push_back(std::move(entry));
    }
  }

  return Expected<void, Error>::Ok();
}

void AttachPivotTables(ZipReader& zip, Workbook& wb, std::vector<PendingPivotTable>& pending_pivots,
                       std::unordered_set<std::string>& consumed_parts, std::unordered_set<std::string>& group_parts,
                       ReadDiagnostics& diagnostics) {
  std::unordered_set<std::uint32_t> unmodelled_ids;
  for (const Workbook::UnmodelledPivotCache& cache : wb.unmodelled_pivot_caches()) {
    unmodelled_ids.insert(cache.cache_id);
  }
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    const std::size_t first_new_pivot = wb.sheet(i).pivot_tables().size();
    std::vector<UnknownRelationship> kept_rels;
    for (PendingPivotTable& pending : pending_pivots) {
      if (pending.sheet != i) {
        continue;
      }
      if (pending.table.has_value() && unmodelled_ids.count(pending.table->pivot_cache_id()) != 0U) {
        log_pivot_part_skipped(kXlsxFormat, pending.rel.target, "cache not modelled", &diagnostics);
        pending.table.reset();
        group_parts.insert(pending.rel.target);
      } else if (!pending.table.has_value() && !pending.definition.external &&
                 group_parts.count(pending.definition.path) != 0U) {
        group_parts.insert(pending.rel.target);
      }
      if (!pending.table.has_value()) {
        kept_rels.push_back(std::move(pending.rel));
        continue;
      }
      consumed_parts.insert(pending.rel.target);
      // The table names its cache by id; its own rels file is regenerated on save.
      ConsumeIfPresent(zip, ooxml::rels_path_for_part(pending.rel.target), consumed_parts);
      wb.sheet(i).add_pivot_table(std::make_unique<pivot::PivotTable>(std::move(*pending.table)));
    }
    assign_read_creation_orders(wb, i, first_new_pivot);
    if (!kept_rels.empty()) {
      std::vector<UnknownRelationship> rels = wb.sheet(i).unknown_relationships();
      for (UnknownRelationship& rel : kept_rels) {
        rels.push_back(std::move(rel));
      }
      wb.sheet(i).set_unknown_relationships(std::move(rels));
    }
  }
}

void MarkUnmodelledPivotParts(const std::unordered_set<std::string>& group_parts, std::vector<PassthroughPart>& parts) {
  if (group_parts.empty()) {
    return;
  }
  std::unordered_set<std::string> tagged = group_parts;
  for (const std::string& path : group_parts) {
    tagged.insert(ooxml::rels_path_for_part(path));
  }
  for (PassthroughPart& part : parts) {
    if (tagged.count(part.path) != 0U) {
      part.retained_origin = PassthroughPart::RetainedOrigin::kUnmodelledPivot;
    }
  }
}

}  // namespace ooxml
}  // namespace io
}  // namespace formulon
