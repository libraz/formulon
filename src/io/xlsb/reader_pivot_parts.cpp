// Loading of an XLSB package's pivot caches and tables into the model, and the
// tagging of the pivot parts the passthrough capture retains.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <memory>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_map>
#include <unordered_set>
#include <utility>
#include <vector>

#include "io/ooxml/package_validator.h"
#include "io/ooxml_defs.h"
#include "io/package_diagnostics.h"
#include "io/pivot_sort_scope.h"
#include "io/pivot_table_reader.h"
#include "io/rich_value_errors.h"
#include "io/xlsb/package_loader.h"
#include "io/xlsb/pivot_cache_bridge.h"
#include "io/xlsb/pivot_cache_definition_records.h"
#include "io/xlsb/pivot_cache_ids.h"
#include "io/xlsb/pivot_part_plan.h"
#include "io/xlsb/pivot_table_bridge.h"
#include "io/xlsb/reader_internal.h"
#include "io/xlsb/record.h"
#include "io/zip_reader.h"
#include "passthrough_part.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_index.h"
#include "pivot/pivot_table.h"
#include "sheet.h"
#include "unknown_relationship.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/strings.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace reader_detail {
namespace {

using detail::FindRelationship;

constexpr std::string_view kXlsbFormat = "xlsb";

/// One cache the workbook's PIVOTCACHEIDS block lists: its id and definition part.
struct BookPivotCache {
  std::uint32_t id = 0;
  std::string definition_path;
};

/// The caches `block` lists, in order, with each relationship id resolved through `book_rels`; empty when the
/// block does not frame.
std::vector<BookPivotCache> BookPivotCaches(const std::vector<std::uint8_t>& block,
                                            const std::vector<UnknownRelationship>& book_rels) {
  const BookPivotCacheIds listed = list_book_pivot_cache_ids(block);
  std::vector<BookPivotCache> out;
  if (!listed.complete) {
    return out;
  }
  for (const BookPivotCacheId& entry : listed.entries) {
    for (const UnknownRelationship& rel : book_rels) {
      if (!rel.target_external && rel.type == kRelPivotCacheDefinition && rel.id == entry.rel_id) {
        out.push_back(BookPivotCache{entry.id, rel.target});
      }
    }
  }
  return out;
}

/// The bytes of `path`, or nullopt when the package lacks it.
std::optional<std::vector<std::uint8_t>> ReadPart(const ZipReader& zip, const std::string& path) {
  if (path.empty() || !zip.has_entry(path)) {
    return std::nullopt;
  }
  auto bytes = zip.read_entry(path);
  return bytes ? std::optional<std::vector<std::uint8_t>>(std::move(bytes.value())) : std::nullopt;
}

/// True when `path` is a `.bin` part directly inside `dir` (which ends in '/').
bool DirectBinPart(std::string_view path, std::string_view dir) {
  return strings::starts_with(path, dir) && strings::ends_with(path, ".bin") &&
         path.find('/', dir.size()) == std::string_view::npos;
}

/// The internal target of `part_path`'s last relationship of `type`; empty when it has none or its rels do not read.
std::string RelatedPart(const ZipReader& zip, const std::string& part_path, std::string_view type) {
  auto target = FindRelationship(zip, part_path, "Type", type, "pivot rels");
  return target ? std::move(target.value()) : std::string();
}

}  // namespace

/// Decodes every pivot cache and table into the model, a cache with every
/// table drawing from it or not at all.
///
/// A group the bridges cannot read is skipped, not failed: its parts stay
/// passthrough with their relationships, as every pivot part did before the
/// model could write them. A modelled group's part bytes are retained, tagged
/// with the model object each fingerprints against, for the writer to keep
/// while the group is unchanged; its relationships are consumed, since the
/// writer relates whichever parts it writes.
void LoadPivotParts(const ZipReader& zip, Workbook& wb, const std::vector<XlsbName>& names,
                    std::vector<UnknownRelationship>& book_rels, std::unordered_set<std::string>& consumed_parts,
                    RetainedPartOrigins& origins, const std::vector<DeferredSpillAnchor>& deferred_spill_anchors,
                    ReadDiagnostics* diagnostics) {
  struct TableRead {
    std::size_t sheet = 0;
    std::string rel_id;
    std::string path;
    std::string definition_path;
    pivot::PivotTable table;
  };
  std::vector<TableRead> tables;
  // Definition parts a table drawing from them, or the cache itself, could not be read for.
  std::unordered_set<std::string> refused;
  // A table part related more than once, from one sheet or several, is not modelled.
  std::unordered_map<std::string, std::size_t> table_rels;
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    for (const UnknownRelationship& rel : wb.sheet(i).unknown_relationships()) {
      if (rel.type == kRelPivotTable && !rel.target_external) {
        ++table_rels[rel.target];
      }
    }
  }
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    for (const UnknownRelationship& rel : wb.sheet(i).unknown_relationships()) {
      if (rel.type != kRelPivotTable || rel.target_external || rel.target.empty()) {
        continue;
      }
      const std::string definition = RelatedPart(zip, rel.target, kRelPivotCacheDefinition);
      // The writer relates a modelled group's parts from where Excel keeps them.
      if (table_rels[rel.target] != 1U || !DirectBinPart(rel.target, "xl/pivotTables/") ||
          !DirectBinPart(definition, "xl/pivotCache/")) {
        log_pivot_part_skipped(kXlsbFormat, rel.target, "table part related twice or outside the pivot folders",
                               diagnostics);
        refused.insert(definition);
        continue;
      }
      const std::optional<std::vector<std::uint8_t>> bytes = ReadPart(zip, rel.target);
      auto table =
          bytes ? pivot_table_from_xlsb(ByteSpan{bytes->data(), bytes->size()})
                : Expected<pivot::PivotTable, Error>(make_error(FormulonErrorCode::kIoRelationshipBroken,
                                                                "pivot table part missing", "context=xlsb_reader"));
      if (!table || definition.empty()) {
        log_pivot_part_skipped(
            kXlsbFormat, rel.target,
            table ? std::string_view("no cache definition") : std::string_view(table.error().message()), diagnostics);
        refused.insert(definition);
        continue;
      }
      tables.push_back(TableRead{i, rel.id, rel.target, definition, std::move(table.value())});
    }
  }
  std::unordered_map<std::string, std::uint32_t> modelled;
  const std::vector<XlsbName> function_names = later_function_names(names);
  for (const BookPivotCache& entry : BookPivotCaches(wb.xlsb_pivot_cache_ids(), book_rels)) {
    const std::string& definition = entry.definition_path;
    if (modelled.count(definition) != 0U || wb.find_pivot_cache(entry.id) != nullptr) {
      continue;
    }
    if (!definition.empty() && refused.count(definition) != 0U) {
      log_pivot_part_skipped(kXlsbFormat, definition, "a pivot table drawing from the cache could not be read",
                             diagnostics);
      continue;
    }
    if (!DirectBinPart(definition, "xl/pivotCache/")) {
      continue;
    }
    const std::optional<std::vector<std::uint8_t>> definition_bytes = ReadPart(zip, definition);
    if (!definition_bytes) {
      continue;
    }
    // A cache saved without its data (`saveData` off) has no records part and names none.
    const auto header = decode_pivot_cache_definition(ByteSpan{definition_bytes->data(), definition_bytes->size()});
    const bool save_data = !header || (header.value().flags & pivot_cache_definition::kCacheSaveData) != 0U;
    // An invalid cache without rich records holds none: a records part it still names is dropped, not read.
    const bool invalid_records = header && (header.value().flags & pivot_cache_definition::kCacheInvalid) != 0U &&
                                 !header.value().rich.has_value();
    const bool holds_records = save_data && !invalid_records;
    const std::string records_path = save_data ? RelatedPart(zip, definition, kRelPivotCacheRecords) : std::string();
    if (holds_records && !DirectBinPart(records_path, "xl/pivotCache/")) {
      continue;
    }
    const std::optional<std::vector<std::uint8_t>> records_bytes =
        holds_records ? ReadPart(zip, records_path)
                      : std::optional<std::vector<std::uint8_t>>(std::vector<std::uint8_t>());
    if (!records_bytes) {
      continue;
    }
    // A kept definition names its records by the id the writer relates them under; a rich cache names them in richInfo.
    if (holds_records && header &&
        (header.value().rich ? header.value().rich->records_rel_id : header.value().records_rel_id) !=
            kPivotCacheRecordsRelId) {
      log_pivot_part_skipped(kXlsbFormat, definition, "records relationship id differs from rId1", diagnostics);
      continue;
    }
    const ByteSpan definition_span{definition_bytes->data(), definition_bytes->size()};
    const ByteSpan records_span{records_bytes->data(), records_bytes->size()};
    auto cache = pivot_cache_from_xlsb(definition_span, records_span, wb.date1904(), function_names);
    // Records that do not read leave the cache modelled from its definition, with the stream kept as read.
    if (!cache && holds_records && cache.error().code != FormulonErrorCode::kSecurityResourceLimit) {
      auto kept = pivot_cache_keeping_unread_records(definition_span, records_span, wb.date1904(), function_names);
      if (kept) {
        log_pivot_part_skipped(kXlsbFormat, records_path, cache.error().message(), diagnostics);
        cache = std::move(kept);
      }
    }
    if (!cache) {
      log_pivot_part_skipped(kXlsbFormat, definition, cache.error().message(), diagnostics);
      continue;
    }
    cache.value().set_cache_id(entry.id);
    wb.add_pivot_cache(std::make_unique<pivot::PivotCache>(std::move(cache.value())));
    modelled.emplace(definition, entry.id);
    consumed_parts.insert(ooxml::rels_path_for_part(definition));
    origins.set(definition,
                RetainedPartOriginTag{PassthroughPart::RetainedOrigin::kPivotCacheDefinition, 0, 0, entry.id});
    if (holds_records) {
      origins.set(records_path,
                  RetainedPartOriginTag{PassthroughPart::RetainedOrigin::kPivotCacheRecords, 0, 0, entry.id});
    } else if (!records_path.empty()) {
      consumed_parts.insert(records_path);
    }
    book_rels.erase(std::remove_if(book_rels.begin(), book_rels.end(),
                                   [&definition](const UnknownRelationship& rel) {
                                     return !rel.target_external && rel.target == definition;
                                   }),
                    book_rels.end());
  }
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    const std::size_t first_new_pivot = wb.sheet(i).pivot_tables().size();
    std::unordered_set<std::string> consumed_rel_ids;
    for (TableRead& read : tables) {
      if (read.sheet != i) {
        continue;
      }
      const auto cache = modelled.find(read.definition_path);
      if (cache == modelled.end()) {
        log_pivot_part_skipped(kXlsbFormat, read.path, "cache not modelled", diagnostics);
        continue;
      }
      read.table.set_pivot_cache_id(cache->second);
      consumed_parts.insert(ooxml::rels_path_for_part(read.path));
      origins.set(read.path, RetainedPartOriginTag{PassthroughPart::RetainedOrigin::kPivotTable, i,
                                                   wb.sheet(i).pivot_tables().size(), 0});
      consumed_rel_ids.insert(read.rel_id);
      wb.sheet(i).add_pivot_table(std::make_unique<pivot::PivotTable>(std::move(read.table)));
    }
    if (!consumed_rel_ids.empty()) {
      std::vector<UnknownRelationship> rels = wb.sheet(i).unknown_relationships();
      rels.erase(std::remove_if(rels.begin(), rels.end(),
                                [&consumed_rel_ids](const UnknownRelationship& rel) {
                                  return consumed_rel_ids.count(rel.id) != 0U;
                                }),
                 rels.end());
      wb.sheet(i).set_unknown_relationships(std::move(rels));
    }
    assign_read_creation_orders(wb, i, first_new_pivot);
  }
  // A cache left unmodelled stays verbatim with its records and every table drawing from it, tagged as one group.
  std::unordered_set<std::string> unmodelled = refused;
  for (const BookPivotCache& entry : BookPivotCaches(wb.xlsb_pivot_cache_ids(), book_rels)) {
    if (modelled.count(entry.definition_path) == 0U) {
      unmodelled.insert(entry.definition_path);
    }
  }
  unmodelled.erase(std::string());
  // Groups with a calculated formula that names a workbook record.
  std::unordered_set<std::string> named;
  for (const std::string& definition : unmodelled) {
    const std::optional<std::vector<std::uint8_t>> bytes = ReadPart(zip, definition);
    if (bytes && names_workbook_records(*bytes)) {
      named.insert(definition);
    }
  }
  const auto tag_group_part = [&origins, &named](const std::string& definition, const std::string& path) {
    if (path.empty()) {
      return;
    }
    const RetainedPartOriginTag tag{PassthroughPart::RetainedOrigin::kUnmodelledPivot, 0, 0, 0,
                                    named.count(definition) != 0U};
    origins.set(path, tag);
    origins.set(ooxml::rels_path_for_part(path), tag);
  };
  for (const std::string& definition : unmodelled) {
    tag_group_part(definition, definition);
    tag_group_part(definition, RelatedPart(zip, definition, kRelPivotCacheRecords));
  }
  for (std::size_t i = 0; i < wb.sheet_count() && !unmodelled.empty(); ++i) {
    for (const UnknownRelationship& rel : wb.sheet(i).unknown_relationships()) {
      if (rel.type != kRelPivotTable || rel.target_external || rel.target.empty()) {
        continue;
      }
      if (const std::string definition = RelatedPart(zip, rel.target, kRelPivotCacheDefinition);
          unmodelled.count(definition) != 0U) {
        tag_group_part(definition, rel.target);
      }
    }
  }
  // Backfills each field's source-column name and each item's label from
  // the bound cache; without it GETPIVOTDATA cannot match a field by name.
  pivot::resolve_all_pivot_names(wb);
  lift_pivot_sort_scopes(wb);
  // A pivot saved blocked is recognised by its anchor's rich value; one whose
  // anchor has none (an older file, or rich parts left passthrough) by its shape.
  restore_deferred_spill_anchors(wb, deferred_spill_anchors);
  wb.adopt_saved_blocked_pivots();
  // Cells and tables are both loaded, so the totals cells settle the columns' totals metadata.
  wb.normalize_table_totals_cells();
}

}  // namespace reader_detail
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
