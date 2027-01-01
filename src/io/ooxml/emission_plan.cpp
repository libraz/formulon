//
// Implementation of the OOXML writer's emission plan. Determines part
// paths, numeric ids, and resolves collisions between writer-generated
// and passthrough parts. No miniz state is touched here; this is pure
// metadata.

#include "io/ooxml/emission_plan.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <limits>
#include <memory>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_set>
#include <utility>
#include <vector>

#include "default_content_type.h"
#include "external_link.h"
#include "io/dynamic_array_formula.h"
#include "io/external_link_use.h"
#include "io/ooxml/drawing_guides.h"
#include "io/ooxml/external_link_writer.h"
#include "io/ooxml/package_validator.h"
#include "io/ooxml/relationship_writer.h"
#include "io/ooxml/sheet_xml_builder.h"
#include "io/ooxml/slicer_cache_part.h"
#include "io/ooxml_defs.h"
#include "io/pivot_built_defaults.h"
#include "io/rich_values.h"
#include "io/xlsb/cf_records.h"
#include "io/xlsb/dv_records.h"
#include "io/xlsb/frt_records.h"
#include "io/xlsb/part_paths.h"
#include "io/xlsb/print_records.h"
#include "io/xlsb/record.h"
#include "io/xlsb/record_ids.h"
#include "passthrough_part.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_table.h"
#include "sheet.h"
#include "table.h"
#include "utils/index_sort.h"
#include "utils/strings.h"
#include "utils/structured_log.h"
#include "workbook.h"

namespace formulon {
namespace io {

std::string NumberedPartPath(std::string_view prefix, std::uint32_t id, std::string_view suffix) {
  std::string path;
  path.reserve(prefix.size() + suffix.size() + 10U);
  path.append(prefix);
  path.append(std::to_string(id));
  path.append(suffix);
  return path;
}

void HoldVerbatimParts(const Workbook& wb, const std::unordered_set<std::string>& left_out,
                       PartNumberAllocator& numbers) {
  for (const PassthroughPart& part : wb.passthrough_parts()) {
    // A relationships part is written with its source part and never holds a number of its own.
    if (part.is_unmodelled() && !strings::ends_with(part.path, ".rels") && left_out.count(part.path) == 0U) {
      numbers.hold(part.path);
    }
  }
}

std::string ClaimPartPath(PartNumberAllocator& numbers, const std::string& path, bool with_rels) {
  // A name of more digits than this keeps them as text and numbers after them.
  constexpr std::size_t kLongestPartNumber = 9;
  const std::size_t name_start = path.rfind('/') == std::string::npos ? 0U : path.rfind('/') + 1U;
  const std::size_t dot = path.rfind('.');
  const std::size_t stem_end = dot == std::string::npos || dot < name_start ? path.size() : dot;
  std::size_t digits = stem_end;
  while (digits > name_start && strings::is_ascii_digit(path[digits - 1U])) {
    --digits;
  }
  std::uint32_t preferred = 0;
  if (stem_end - digits > kLongestPartNumber) {
    digits = stem_end;
  }
  for (std::size_t i = digits; i < stem_end; ++i) {
    preferred = preferred * 10U + static_cast<std::uint32_t>(path[i] - '0');
  }
  const std::string prefix = path.substr(0, digits);
  const std::string suffix = path.substr(stem_end);
  const auto name = [&](std::uint32_t n) { return n == preferred ? path : NumberedPartPath(prefix, n, suffix); };
  const std::uint32_t number = numbers.claim(preferred, [&](std::uint32_t n) {
    std::vector<std::string> family{name(n)};
    if (with_rels) {
      family.push_back(ooxml::rels_path_for_part(family.front()));
    }
    return family;
  });
  return name(number);
}

bool SupersededByGenerated(const PassthroughPart& part, const std::unordered_set<std::string>& generated,
                           std::string_view event, WriteDiagnostics* diagnostics) {
  if (generated.count(part_name_key(part.path)) == 0U) {
    return false;
  }
  if (part.is_unmodelled()) {
    RecordDroppedPart(event, part.path, "generated_path_wins", diagnostics);
  }
  return true;
}

bool ClaimPassthroughName(const PassthroughPart& part, std::unordered_set<std::string>& kept_names,
                          std::string_view event, WriteDiagnostics* diagnostics) {
  if (kept_names.insert(part_name_key(part.path)).second) {
    return true;
  }
  RecordDroppedPart(event, part.path, "duplicate_passthrough_path", diagnostics);
  return false;
}

void KeepPassthroughPart(const PassthroughPart& part, std::string_view content_type,
                         std::vector<PassthroughPart>& repaired, std::vector<const PassthroughPart*>& kept,
                         WriteDiagnostics* diagnostics) {
  std::size_t refused = 0;
  if (std::optional<PassthroughPart> copy = drawing_guides::without_undefined_guides(part, content_type, &refused)) {
    repaired.push_back(std::move(*copy));
    kept.push_back(&repaired.back());
    if (diagnostics != nullptr) {
      diagnostics->deferred_feature_count += static_cast<std::uint32_t>(refused);
    }
    return;
  }
  kept.push_back(&part);
}

bool IsConvertedChartsheet(const Sheet& sheet) {
  return sheet.is_opaque_ooxml_sheet() && strings::ends_with(sheet.opaque_ooxml_relationship_type(), "/chartsheet") &&
         strings::ends_with(sheet.opaque_ooxml_part_path(), ".bin");
}

bool IsKeptOpaqueSheet(const Sheet& sheet) {
  return sheet.is_opaque_ooxml_sheet() && (!strings::ends_with(sheet.opaque_ooxml_part_path(), ".bin") ||
                                           strings::ends_with(sheet.opaque_ooxml_relationship_type(), "/chartsheet"));
}

bool HasPassthroughPart(const EmissionPlan& plan, std::string_view path) {
  return plan.passthrough_path_index.contains(plan.passthrough_kept, path);
}

namespace {

const PassthroughPart* FindPassthroughPartLinear(const std::vector<const PassthroughPart*>& passthrough_kept,
                                                 std::string_view path) {
  for (const PassthroughPart* part : passthrough_kept) {
    if (part != nullptr && part->path == path) {
      return part;
    }
  }
  return nullptr;
}

}  // namespace

void PassthroughPathIndex::reset(const std::vector<const PassthroughPart*>& parts) {
  order_.clear();
  source_data_ = parts.data();
  source_size_ = parts.size();
  prepared_ = false;
  if (parts.size() > std::numeric_limits<std::uint32_t>::max()) {
    return;
  }
  const auto less = [&parts](std::uint32_t lhs, std::uint32_t rhs) {
    const PassthroughPart* const left = parts[lhs];
    const PassthroughPart* const right = parts[rhs];
    if (left == nullptr) {
      return false;
    }
    if (right == nullptr) {
      return true;
    }
    return left->path < right->path;
  };
  order_.resize(parts.size());
  bool ordered = true;
  for (std::uint32_t i = 0; i < parts.size(); ++i) {
    order_[i] = i;
    if (i != 0 && less(i, i - 1U)) {
      ordered = false;
    }
  }
  if (!ordered) {
    sort_index_order(order_, make_index_less(less));
  }
  prepared_ = true;
}

const PassthroughPart* PassthroughPathIndex::find(const std::vector<const PassthroughPart*>& parts,
                                                  std::string_view path) const {
  if (!prepared_ || parts.data() != source_data_ || parts.size() != source_size_) {
    return FindPassthroughPartLinear(parts, path);
  }

  std::size_t first = 0;
  std::size_t last = order_.size();
  while (first < last) {
    const std::size_t middle = first + (last - first) / 2U;
    const PassthroughPart* const part = parts[order_[middle]];
    if (part == nullptr || part->path.compare(path) >= 0) {
      last = middle;
    } else {
      first = middle + 1U;
    }
  }
  if (first == order_.size()) {
    return nullptr;
  }
  const PassthroughPart* const match = parts[order_[first]];
  return match != nullptr && match->path == path ? match : nullptr;
}

bool PassthroughPathIndex::contains(const std::vector<const PassthroughPart*>& parts, std::string_view path) const {
  return find(parts, path) != nullptr;
}

bool IsXlsbBinaryContentType(std::string_view content_type) {
  constexpr std::string_view kVendorPrefix = "application/vnd.ms-excel.";
  constexpr std::string_view kXmlSuffix = "+xml";
  return content_type.size() > kVendorPrefix.size() && strings::starts_with(content_type, kVendorPrefix) &&
         !strings::ends_with(content_type, kXmlSuffix);
}

namespace {

/// Returns the `part_name_key` of every writer-owned path reserved before passthrough collision handling.
/// Some reserved paths (notably empty sheet `.rels` parts) are ultimately not
/// emitted, but reserving them keeps a source passthrough copy from winning
/// the collision before its relationships can be planned.
std::unordered_set<std::string> BuildGeneratedPathSet(
    const Workbook& wb, const std::vector<std::string>& sheet_paths,
    const std::vector<EmissionPlan::PerSheetTable>& flat_tables,
    const std::vector<EmissionPlan::PivotCachePlan>& pivot_caches,
    const std::vector<std::vector<EmissionPlan::PivotTablePlan>>& pivot_tables_by_sheet,
    const std::vector<EmissionPlan::CommentsPlan>& comments_by_sheet,
    const std::vector<EmissionPlan::ExternalLinkPlan>& external_links, bool generated_shared_strings,
    bool generated_metadata, bool generated_rich_values) {
  std::unordered_set<std::string> paths;
  paths.insert("[Content_Types].xml");
  paths.insert("_rels/.rels");
  paths.insert(std::string(kWorkbookPartPath));
  paths.insert("xl/_rels/workbook.xml.rels");
  paths.insert(std::string(kStylesPartPath));
  if (generated_shared_strings) {
    paths.insert(std::string(kSharedStringsPartPath));
  }
  if (generated_metadata) {
    paths.insert(std::string(kMetadataPartPath));
  }
  if (generated_rich_values) {
    paths.insert(std::string(kRdRichValuePartPath));
    paths.insert(std::string(kRdRichValueStructurePartPath));
    paths.insert(std::string(kRdRichValueTypesPartPath));
  }
  // Each sheet's part and rels, reserved even when the eventual rels document has no relationships, so a source copy
  // can never win over the writer's own sheet rels output; a kept opaque sheet's part is written from passthrough.
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    if (!IsKeptOpaqueSheet(wb.sheet(i)) || IsConvertedChartsheet(wb.sheet(i))) {
      paths.insert(sheet_paths[i]);
      paths.insert(ooxml::rels_path_for_part(sheet_paths[i]));
    }
  }
  for (const EmissionPlan::PerSheetTable& t : flat_tables) {
    paths.insert(t.path);
    // Sheet rels for sheets that own tables are also generated.
  }
  // Pivot-cache parts: definition, records, and definition rels.
  for (const EmissionPlan::PivotCachePlan& c : pivot_caches) {
    paths.insert(c.definition_path);
    if (!c.records_path.empty()) {
      paths.insert(c.records_path);
      paths.insert(c.definition_rels_path);
    }
  }
  // Pivot-table parts (one per pivot table, package-wide) plus the rels
  // file naming the cache definition each one draws from.
  for (const auto& per_sheet : pivot_tables_by_sheet) {
    for (const EmissionPlan::PivotTablePlan& t : per_sheet) {
      paths.insert(t.path);
      if (!t.cache_definition_target.empty()) {
        paths.insert(t.rels_path);
      }
    }
  }
  // Comment / VML parts (one per sheet that has at least one comment).
  for (const EmissionPlan::CommentsPlan& c : comments_by_sheet) {
    if (c.numeric_id == 0) {
      continue;
    }
    if (!c.comments_path.empty()) {
      paths.insert(c.comments_path);
    }
    paths.insert(c.vml_path);
    if (!c.threaded_path.empty()) {
      paths.insert(c.threaded_path);
    }
  }
  if (!wb.persons().empty()) {
    paths.insert(std::string(kPersonsPartPath));
  }
  // Per-link rels files for written external links — the writer generates
  // these from the captured `ExternalLinkRecord`s.
  for (const EmissionPlan::ExternalLinkPlan& link : external_links) {
    if (link.written) {
      paths.insert(ooxml::rels_path_for_part(link.part_path));
    }
  }
  std::unordered_set<std::string> keys;
  for (const std::string& path : paths) {
    keys.insert(part_name_key(path));
  }
  return keys;
}

/// Resolves the content type a passthrough part will actually be served
/// under: its own `<Override>` type when it has one, otherwise the
/// source `<Default>` registration for its extension. Default-typed
/// parts deliberately carry an empty `content_type` (the registry
/// travels separately on the Workbook), so the two must be recombined
/// before any decision keyed on the type.
std::string_view EffectiveContentType(const Workbook& wb, const PassthroughPart& part) {
  if (!part.content_type.empty()) {
    return part.content_type;
  }
  const std::string extension = ooxml::extension_of_part(part.path);
  if (extension.empty()) {
    return {};
  }
  for (const DefaultContentType& def : wb.default_content_types()) {
    if (strings::to_ascii_lower(def.extension) == extension) {
      return def.content_type;
    }
  }
  return {};
}

/// The part `rels_path` (`dir/_rels/name.rels`) relates from, `dir/name`; empty
/// for any other path.
std::string RelsOwner(std::string_view rels_path) {
  constexpr std::string_view kRelsDir = "_rels/";
  constexpr std::string_view kRelsExt = ".rels";
  const std::size_t slash = rels_path.rfind('/');
  const std::size_t dir_start = slash == std::string_view::npos ? 0U : slash + 1U;
  const std::size_t rels_dir = dir_start >= kRelsDir.size() ? dir_start - kRelsDir.size() : std::string_view::npos;
  if (rels_dir == std::string_view::npos || rels_path.substr(rels_dir, kRelsDir.size()) != kRelsDir ||
      rels_path.size() <= dir_start + kRelsExt.size() ||
      rels_path.substr(rels_path.size() - kRelsExt.size()) != kRelsExt) {
    return {};
  }
  std::string owner(rels_path.substr(0, rels_dir));
  owner.append(rels_path.substr(dir_start, rels_path.size() - kRelsExt.size() - dir_start));
  return owner;
}

/// True when `path` names a loaded part this package can carry verbatim.
bool HasRetainedPart(const Workbook& wb, const std::vector<const PassthroughPart*>& source_parts,
                     const PassthroughPathIndex& source_index, std::string_view path) {
  const PassthroughPart* const part = source_index.find(source_parts, path);
  return part != nullptr && !IsXlsbBinaryContentType(EffectiveContentType(wb, *part));
}

/// Whether a save adds Excel's failed-refresh mark to a listed sheet the loaded body
/// carries without cached data, so the body cannot be kept verbatim.
bool GainsRefreshMark(const ExternalBook& book) {
  for (std::uint32_t s = 0; s < book.sheet_names.size(); ++s) {
    if (!book.sheet_has_data(s) && !book.sheet_refresh_failed(s)) {
      return true;
    }
  }
  return false;
}

/// Plans every external link in index order. A loaded body the model still
/// matches is kept; an OLE / DDE link without one cannot be rebuilt and is
/// not written; every other link gets a generated body. A link the save drops
/// (`written_external_link_indices`) is not planned. A new link, a link after
/// a dropped one and a link loaded from another position's
/// `externalLink<k>.xml` are written at `externalLink<k>.xml` for their own
/// position `k`; a loaded part outside that naming keeps its path. Every
/// loaded part and rels left behind goes into `dropped_paths`.
void PlanExternalLinks(const Workbook& wb, const std::vector<const PassthroughPart*>& source_parts,
                       const PassthroughPathIndex& source_index, std::size_t first_rid, EmissionPlan& plan,
                       std::unordered_set<std::string>& dropped_paths) {
  const std::vector<std::uint32_t> kept = written_external_link_indices(wb, SavedPackage::kXlsx);
  std::vector<const ExternalLinkRecord*> records = wb.external_links_by_index(/*skip_ole_dde=*/false);
  const auto leave_behind = [&dropped_paths](const std::string& path) {
    if (!path.empty()) {
      dropped_paths.insert(path);
      dropped_paths.insert(ooxml::rels_path_for_part(path));
    }
  };
  // A link after the first dropped one changes its position; a link at an `.xml` path of another position moves too.
  std::uint32_t first_dropped_index = std::numeric_limits<std::uint32_t>::max();
  std::size_t kept_count = 0U;
  for (std::size_t i = 0; i < records.size(); ++i) {
    const ExternalLinkRecord* r = records[i];
    if (std::binary_search(kept.begin(), kept.end(), r->index)) {
      records[kept_count++] = r;
    } else {
      first_dropped_index = std::min(first_dropped_index, r->index);
      leave_behind(r->part_path);
    }
  }
  records.resize(kept_count);
  const bool any_sheetless = std::any_of(records.begin(), records.end(),
                                         [](const ExternalLinkRecord* r) { return r->book.sheet_names.empty(); });
  const std::vector<std::uint32_t> table_links =
      any_sheetless ? table_reference_link_indices(wb) : std::vector<std::uint32_t>();
  std::vector<std::uint32_t> written_indices;
  for (std::size_t i = 0; i < records.size(); ++i) {
    const ExternalLinkRecord& rec = *records[i];
    EmissionPlan::ExternalLinkPlan entry;
    entry.record = &rec;
    entry.workbook_rid = static_cast<std::uint32_t>(first_rid + i);
    entry.part_path = rec.part_path;
    const std::string dense_path =
        NumberedPartPath("xl/externalLinks/externalLink", static_cast<std::uint32_t>(i + 1U), ".xml");
    const bool numbered_part = strings::starts_with(rec.part_path, "xl/externalLinks/externalLink") &&
                               strings::ends_with(rec.part_path, ".xml");
    const bool moves = rec.part_path != dense_path && (rec.index > first_dropped_index || numbered_part);
    // A link with no sheet entry that an external table reference names is saved with the target's stem as its one
    // sheet, as Excel saves it; the loaded link is left as it is.
    std::string stem_sheet;
    if (rec.book.sheet_names.empty() && std::binary_search(table_links.begin(), table_links.end(), rec.index)) {
      stem_sheet = external_link_file_stem(rec);
    }
    if (!moves && !rec.body_stale && stem_sheet.empty() && !GainsRefreshMark(rec.book) &&
        HasRetainedPart(wb, source_parts, source_index, rec.part_path)) {
      entry.written = true;
    } else if (rec.kind != ExternalLinkRecord::Kind::kOleLink && rec.kind != ExternalLinkRecord::Kind::kDdeLink) {
      if (moves) {
        leave_behind(rec.part_path);
        entry.part_path = dense_path;
      } else if (!strings::ends_with(rec.part_path, ".xml")) {
        entry.part_path = dense_path;
      }
      if (stem_sheet.empty()) {
        entry.generated_body = BuildExternalLinkXml(wb, rec);
      } else {
        ExternalLinkRecord saved = rec;
        saved.book.sheet_names.push_back(std::move(stem_sheet));
        entry.generated_body = BuildExternalLinkXml(wb, saved);
      }
      entry.written = true;
    }
    if (entry.written) {
      written_indices.push_back(rec.index);
    }
    plan.external_links.push_back(std::move(entry));
  }
  plan.external_link_ordinals = ExternalLinkOrdinals(wb, std::move(written_indices));
}

/// Record blocks an .xlsb sheet keeps in its tail that the .xlsx save has no converter for, though Excel's .xlsx keeps
/// them: OLE objects, ActiveX controls, a background picture, a header/footer drawing, and a notes or form-control
/// drawing, AutoFilter, sort-state, consolidation, conditional-format, data-validation or web-publish block the reader
/// could not take apart.
/// A sort state nested in an AutoFilter goes with it, and a custom view's records are not the sheet's.
std::size_t UnwrittenTailBlocks(const XlsbSheetTail& tail) {
  std::size_t lost = 0U;
  std::uint16_t skip_to = 0U;
  for (const std::vector<std::uint8_t>* slot :
       {&tail.before_merges, &tail.after_merges_before_hyperlinks, &tail.after_hyperlinks}) {
    for (const xlsb::FramedRecord& rec : xlsb::split_records(*slot)) {
      if (skip_to != 0U) {
        skip_to = rec.type == skip_to ? std::uint16_t{0} : skip_to;
        continue;
      }
      switch (rec.type) {
        case xlsb::kBrtBeginUserShViews:
          skip_to = xlsb::kBrtEndUserShViews;
          break;
        case xlsb::kBeginAFilter:
          skip_to = xlsb::kBrtEndAFilter;
          ++lost;
          break;
        case xlsb::kBrtBeginDCon:
        case xlsb::kBrtBeginSortState:
        case xlsb::kBrtBeginConditionalFormatting:
        case xlsb::kBrtBeginDVals:
        case xlsb::kBrtBeginWebPubItems:
        case xlsb::kBrtBeginOleObjects:
        case xlsb::kBrtBeginActiveXControls:
        case xlsb::kBrtBkhim:
        case xlsb::kBrtLegacyDrawing:
        case xlsb::kBrtLegacyDrawingHF:
          ++lost;
          break;
        default:
          break;
      }
    }
  }
  return lost;
}

}  // namespace

// Comments / VML parts. One package-wide numeric counter; each sheet
// with at least one note or thread gets a `comments<N>.xml` and a
// matching `vmlDrawing<N>.vml` (a thread is also written as a legacy
// stub note), plus `threadedComment<N>.xml` when it has threads. The
// numeric id matches between them so the sheet rels file pairs them by
// ordinal. A number any of the three paths of which a kept part holds (a
// header/footer VML, say) is skipped; a sheet's own note drawing is the
// writer's copy and holds nothing.
std::vector<EmissionPlan::CommentsPlan> plan_comment_parts(
    const Workbook& wb, const std::vector<const PassthroughPart*>& source_passthrough,
    const PassthroughPathIndex& source_passthrough_index, std::string_view comments_extension,
    PartNumberAllocator& numbers) {
  std::vector<EmissionPlan::CommentsPlan> out(wb.sheet_count());
  std::uint32_t next_comments_id = 1;
  for (std::size_t s = 0; s < wb.sheet_count(); ++s) {
    const Sheet& sheet = wb.sheet(s);
    const bool has_notes = !sheet.comments().empty() || !sheet.threaded_comments().empty();
    // A drawing of form controls alone still needs its VML part and link.
    if (!has_notes && sheet.comment_vml_extra_xml().empty()) {
      continue;
    }
    EmissionPlan::CommentsPlan entry;
    entry.numeric_id = numbers.claim(next_comments_id, [comments_extension](std::uint32_t n) {
      return std::vector<std::string>{NumberedPartPath("xl/comments", n, comments_extension),
                                      NumberedPartPath("xl/drawings/vmlDrawing", n, ".vml"),
                                      NumberedPartPath("xl/threadedComments/threadedComment", n, ".xml")};
    });
    next_comments_id = entry.numeric_id + 1U;
    if (has_notes) {
      entry.comments_path = NumberedPartPath("xl/comments", entry.numeric_id, comments_extension);
    }
    entry.vml_path = NumberedPartPath("xl/drawings/vmlDrawing", entry.numeric_id, ".vml");
    if (!sheet.threaded_comments().empty()) {
      entry.threaded_path = NumberedPartPath("xl/threadedComments/threadedComment", entry.numeric_id, ".xml");
    }
    // Detect whether this sheet still carries its original VML bytes. Do
    // not infer the source from a newly assigned output number: removing a
    // preceding commented sheet renumbers output parts but must not discard
    // the surviving sheet's shape geometry. Bytes whose shapes no longer
    // match the comment anchors are regenerated instead.
    if (!sheet.comment_vml_path().empty() && sheet.comment_vml_shapes() == sheet.comment_shapes()) {
      entry.vml_source = source_passthrough_index.find(source_passthrough, sheet.comment_vml_path());
    }
    out[s] = std::move(entry);
  }
  return out;
}

EmissionPlan BuildEmissionPlan(const Workbook& wb, bool generated_shared_strings, WriteDiagnostics* diagnostics,
                               VerbatimMetadataConversion metadata) {
  EmissionPlan plan;
  plan.generated_shared_strings = generated_shared_strings;
  plan.generated_persons = !wb.persons().empty();
  if (wb.location() && wb.location()->directory) {
    plan.book_directory = *wb.location()->directory;
  }
  plan.stale_formulas = wb.saves_stale_formulas();
  plan.recalc_marks = wb.saved_recalc_marks();
  plan.custom_views = xlsb::plan_record_custom_views(wb);
  if (diagnostics != nullptr) {
    diagnostics->deferred_feature_count += static_cast<std::uint32_t>(plan.custom_views.refused_book_views);
    for (const std::size_t orphans : plan.custom_views.orphan_sheet_views) {
      diagnostics->deferred_feature_count += static_cast<std::uint32_t>(orphans);
    }
    for (std::size_t s = 0; s < wb.sheet_count(); ++s) {
      const Sheet& sheet = wb.sheet(s);
      // A macro or dialog sheet of an .xlsb is written as a worksheet of its stored values.
      if (sheet.is_opaque_ooxml_sheet() && !IsKeptOpaqueSheet(sheet)) {
        StructuredLog("ooxml_writer.sheet_written_as_worksheet")
            .field("sheet_index", static_cast<std::int64_t>(s))
            .warn();
        ++diagnostics->deferred_feature_count;
      }
      // An xlsb sheet's print records the reader could not state exactly stay retained for an xlsb save only.
      if (const std::uint32_t lost =
              xlsb::unwritten_print_families(sheet.xlsb_tail().after_hyperlinks, sheet.print_settings());
          lost != 0U) {
        StructuredLog("ooxml_writer.print_records_left_out")
            .field("sheet_index", static_cast<std::int64_t>(s))
            .field("families", static_cast<std::int64_t>(lost))
            .warn();
        diagnostics->deferred_feature_count += lost;
      }
      if (const std::size_t blocks = UnwrittenTailBlocks(sheet.xlsb_tail()); blocks != 0U) {
        StructuredLog("ooxml_writer.tail_records_left_out")
            .field("sheet_index", static_cast<std::int64_t>(s))
            .field("blocks", static_cast<std::int64_t>(blocks))
            .warn();
        diagnostics->deferred_feature_count += static_cast<std::uint32_t>(blocks);
      }
    }
  }
  plan.tables_by_sheet.assign(wb.sheet_count(), {});
  // A retained `xl/metadata.xml` keeps today's meaning and blocks generated
  // rich values (`rich_value_parts_kept_verbatim`); otherwise the writer
  // generates the part for dynamic-array formulas and rich values alike.
  plan.rich_errors = build_rich_value_table(wb);
  plan.converted_metadata = std::move(metadata.bytes);
  if (const std::string_view reason = rich_value_fallback_reason(wb); !reason.empty()) {
    // The rich values go out verbatim with each cell's vm; a rich error saved plain or a dropped metadata part is lost.
    StructuredLog("ooxml_writer.rich_values_kept_verbatim").field("reason", reason).warn();
    if (diagnostics != nullptr && (plan.rich_errors.plain_rich_errors || metadata.dropped)) {
      ++diagnostics->deferred_feature_count;
    }
  }
  RichValueRelPlan rich_value_rels = plan_rich_value_rels(wb, plan.rich_errors);
  plan.rich_value_rel_parts = std::move(rich_value_rels.parts);
  bool retained_metadata = false;
  for (const PassthroughPart& part : wb.passthrough_parts()) {
    retained_metadata = retained_metadata || part.path == kMetadataPartPath;
  }
  plan.metadata_dynamic_arrays =
      !retained_metadata && !plan.converted_metadata.has_value() && has_dynamic_array_formula(wb);
  plan.generated_metadata =
      plan.converted_metadata.has_value() || plan.metadata_dynamic_arrays || !plan.rich_errors.empty();

  // The source workbook list is stable for the lifetime of this plan. Keep a
  // pointer view so external-link and comment-VML lookups share one sorted
  // path index without copying part payloads.
  std::vector<const PassthroughPart*> source_passthrough;
  bool needs_source_index = !wb.external_links().empty();
  for (std::size_t i = 0; i < wb.sheet_count() && !needs_source_index; ++i) {
    needs_source_index = !wb.sheet(i).comment_vml_path().empty();
  }
  PassthroughPathIndex source_passthrough_index;
  if (needs_source_index) {
    source_passthrough.reserve(wb.passthrough_parts().size());
    for (const PassthroughPart& part : wb.passthrough_parts()) {
      source_passthrough.push_back(&part);
    }
    source_passthrough_index.reset(source_passthrough);
  }

  // An `.xlsb` source's binary parts cannot be written here; a pivot table the
  // reader could not model goes with them, its cache and every relationship
  // to either included, and is counted as a pivot left out.
  std::unordered_set<std::string> binary_parts;
  std::unordered_set<std::string> converted_chartsheets;
  for (std::size_t si = 0; si < wb.sheet_count(); ++si) {
    if (IsConvertedChartsheet(wb.sheet(si))) {
      converted_chartsheets.insert(wb.sheet(si).opaque_ooxml_part_path());
    }
  }
  for (const PassthroughPart& part : wb.passthrough_parts()) {
    if (IsXlsbBinaryContentType(EffectiveContentType(wb, part))) {
      binary_parts.insert(part.path);
    }
  }
  for (std::size_t si = 0; si < wb.sheet_count() && diagnostics != nullptr; ++si) {
    for (const UnknownRelationship& rel : wb.sheet(si).unknown_relationships()) {
      if (rel.type == kRelPivotTable && !rel.target_external && binary_parts.count(rel.target) != 0U) {
        ++diagnostics->deferred_feature_count;
      }
    }
  }
  // A verbatim pivot group a reference edit made stale is left out whole; its relationships go with it.
  const std::unordered_set<std::string> stale_pivot_parts =
      StaleUnmodelledPivotParts(wb, "xlsx", binary_parts, diagnostics);
  // Generated parts are numbered clear of the parts the save writes verbatim, which keep their paths.
  std::unordered_set<std::string> left_out = binary_parts;
  left_out.insert(stale_pivot_parts.begin(), stale_pivot_parts.end());
  PartNumberAllocator numbers;
  HoldVerbatimParts(wb, left_out, numbers);
  plan.sheet_paths.reserve(wb.sheet_count());
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    const Sheet& sheet = wb.sheet(i);
    const std::string& source = sheet.opaque_ooxml_part_path();
    if (IsConvertedChartsheet(sheet)) {
      plan.sheet_paths.push_back(
          ClaimPartPath(numbers, source.substr(0, source.size() - 4U) + ".xml", /*with_rels=*/true));
    } else if (IsKeptOpaqueSheet(sheet)) {
      plan.sheet_paths.push_back(source);
    } else {
      plan.sheet_paths.push_back(
          ClaimPartPath(numbers, NumberedPartPath("xl/worksheets/sheet", static_cast<std::uint32_t>(i + 1U), ".xml"),
                        /*with_rels=*/true));
    }
  }

  // Distribute tables to their owning sheets, assigning fallback
  // numeric ids when the source `id` is 0 (which would collide with
  // every other id-less table) or repeats an earlier table's id, which
  // would name the same part; the first table keeps the id, as on xlsb.
  std::vector<EmissionPlan::PerSheetTable> flat_tables;
  std::unordered_set<std::uint32_t> used_ids;
  std::unordered_set<std::uint32_t> planned_ids;
  for (const TableMetadata& t : wb.tables()) {
    used_ids.insert(t.id);
  }
  std::uint32_t next_fallback_id = 1;
  for (const TableMetadata& t : wb.tables()) {
    if (t.sheet_index >= wb.sheet_count()) {
      // Defensive: stale metadata referencing a removed sheet. Skip
      // rather than crash; round-trip preserves what is consistent.
      // `write_ooxml_with_result` rejects this workbook with
      // `kIoWriteFailed` before it builds a plan, so a caller loses the
      // save rather than the table; the branch stays for any future
      // caller that builds a plan directly.
      StructuredLog("ooxml_writer.table_skipped")
          .field("reason", std::string_view("sheet_index_out_of_range"))
          .field("sheet_index", static_cast<std::int64_t>(t.sheet_index))
          .field("sheet_count", static_cast<std::int64_t>(wb.sheet_count()))
          .field("table_name", t.name)
          .warn();
      if (diagnostics != nullptr) {
        ++diagnostics->deferred_feature_count;
      }
      continue;
    }
    EmissionPlan::PerSheetTable entry;
    entry.table = &t;
    entry.numeric_id = t.id;
    if (entry.numeric_id == 0 || !planned_ids.insert(entry.numeric_id).second) {
      // Find the first unused fallback id so generated filenames stay
      // unique across all tables in the package.
      while (used_ids.count(next_fallback_id) != 0U) {
        ++next_fallback_id;
      }
      entry.numeric_id = next_fallback_id;
      used_ids.insert(entry.numeric_id);
      planned_ids.insert(entry.numeric_id);
      ++next_fallback_id;
      StructuredLog("ooxml_writer.table_id_fallback")
          .field("table_name", t.name)
          .field("assigned_id", static_cast<std::int64_t>(entry.numeric_id))
          .warn();
      if (diagnostics != nullptr) {
        ++diagnostics->renumbered_part_count;
      }
    }
    entry.path =
        ClaimPartPath(numbers, NumberedPartPath("xl/tables/table", entry.numeric_id, ".xml"), /*with_rels=*/false);
    plan.tables_by_sheet[t.sheet_index].push_back(entry);
    flat_tables.push_back(entry);
  }

  // Pivot caches in document order. The workbook-rels rId integer for
  // each cache definition starts after the styles relationship: sheets
  // occupy rId1..rId(N), styles uses rId(N+1), pivot caches use
  // rId(N+2)+. The numeric_id drives the package-relative path.
  //
  // A cache no pivot table draws from and no slicer is over is not written:
  // the desktop spreadsheet drops it on save, and removing a pivot leaves its
  // cache in the model so an undo can recreate the pivot against the same
  // cache id.
  plan.pivot_caches.reserve(wb.pivot_caches().size());
  std::unordered_set<std::uint32_t> used_cache_ids;
  for (std::size_t s = 0; s < wb.sheet_count(); ++s) {
    for (const std::unique_ptr<pivot::PivotTable>& table : wb.sheet(s).pivot_tables()) {
      if (table != nullptr) {
        used_cache_ids.insert(table->pivot_cache_id());
      }
    }
  }
  std::uint32_t next_cache_number = 1;
  for (std::size_t source = 0; source < wb.pivot_caches().size(); ++source) {
    const pivot::PivotCache* cache = wb.pivot_caches()[source].get();
    if (cache == nullptr) {
      continue;
    }
    const bool slicers_only = used_cache_ids.count(cache->cache_id()) == 0U;
    if (slicers_only && !ooxml::pivot_cache_has_slicers(wb, *cache)) {
      continue;
    }
    const std::size_t i = plan.pivot_caches.size();
    EmissionPlan::PivotCachePlan entry;
    entry.cache = cache;
    entry.numeric_id = numbers.claim(next_cache_number, [](std::uint32_t n) {
      return std::vector<std::string>{NumberedPartPath("xl/pivotCache/pivotCacheDefinition", n, ".xml"),
                                      NumberedPartPath("xl/pivotCache/_rels/pivotCacheDefinition", n, ".xml.rels"),
                                      NumberedPartPath("xl/pivotCache/pivotCacheRecords", n, ".xml"),
                                      NumberedPartPath("xl/pivotCache/richPivotRecords", n, ".xml")};
    });
    next_cache_number = entry.numeric_id + 1U;
    entry.cache_id = cache->cache_id();
    entry.slicers_only = slicers_only;
    entry.definition_path = NumberedPartPath("xl/pivotCache/pivotCacheDefinition", entry.numeric_id, ".xml");
    // saveData=0 or invalid records write neither the records part nor the rels file naming it; an unread records
    // part is written back as read.
    if (cache->save_data() && (!cache->records_invalid() || !cache->unread_records_xml().empty())) {
      entry.rich_records = cache_has_rich_records(*cache);
      entry.records_path =
          NumberedPartPath(entry.rich_records ? "xl/pivotCache/richPivotRecords" : "xl/pivotCache/pivotCacheRecords",
                           entry.numeric_id, ".xml");
      entry.definition_rels_path =
          NumberedPartPath("xl/pivotCache/_rels/pivotCacheDefinition", entry.numeric_id, ".xml.rels");
    }
    // sheets rId1..rId(sheet_count), styles rId(sheet_count+1),
    // first cache rId(sheet_count+2). Cast safe: workbook size is
    // bounded well within uint32 range.
    entry.workbook_rid = FirstOptionalRelId(wb.sheet_count(), generated_shared_strings) + static_cast<std::uint32_t>(i);
    plan.pivot_caches.push_back(std::move(entry));
  }

  // Pivot tables grouped by sheet, with a package-wide numeric counter.
  plan.pivot_tables_by_sheet.assign(wb.sheet_count(), {});
  std::uint32_t next_pivot_table_id = 1;
  for (std::size_t s = 0; s < wb.sheet_count(); ++s) {
    // Excel numbers a sheet's pivots newest first.
    std::vector<const pivot::PivotTable*> sheet_pivots;
    for (const std::unique_ptr<pivot::PivotTable>& uptr : wb.sheet(s).pivot_tables()) {
      if (uptr != nullptr) {
        sheet_pivots.push_back(uptr.get());
      }
    }
    sort_by_index(sheet_pivots, [](const pivot::PivotTable* a, const pivot::PivotTable* b) {
      return a->creation_order() > b->creation_order();
    });
    for (const pivot::PivotTable* tbl : sheet_pivots) {
      EmissionPlan::PivotTablePlan entry;
      entry.table = tbl;
      entry.numeric_id = numbers.claim(next_pivot_table_id, [](std::uint32_t n) {
        return std::vector<std::string>{NumberedPartPath("xl/pivotTables/pivotTable", n, ".xml"),
                                        NumberedPartPath("xl/pivotTables/_rels/pivotTable", n, ".xml.rels")};
      });
      next_pivot_table_id = entry.numeric_id + 1U;
      entry.path = NumberedPartPath("xl/pivotTables/pivotTable", entry.numeric_id, ".xml");
      entry.rels_path = NumberedPartPath("xl/pivotTables/_rels/pivotTable", entry.numeric_id, ".xml.rels");
      // The rels file names the definition of the cache this table draws from; a table whose cache id matches
      // nothing leaves the target empty.
      for (const EmissionPlan::PivotCachePlan& c : plan.pivot_caches) {
        if (c.cache_id == tbl->pivot_cache_id()) {
          entry.cache_definition_target = TargetRelativeToPart(entry.path, c.definition_path);
          break;
        }
      }
      plan.pivot_tables_by_sheet[s].push_back(std::move(entry));
    }
  }

  plan.comments_by_sheet = plan_comment_parts(wb, source_passthrough, source_passthrough_index, ".xml", numbers);

  // External link relationships. Assigned rIds follow the pivot caches
  // in the workbook-rels numbering scheme, mirroring how Excel emits
  // them when multiple optional sections coexist.
  std::unordered_set<std::string> regenerated_link_bodies;
  PlanExternalLinks(wb, source_passthrough, source_passthrough_index,
                    static_cast<std::size_t>(FirstOptionalRelId(wb.sheet_count(), generated_shared_strings)) +
                        plan.pivot_caches.size(),
                    plan, regenerated_link_bodies);
  for (const EmissionPlan::ExternalLinkPlan& link : plan.external_links) {
    if (!link.generated_body.empty()) {
      regenerated_link_bodies.insert(link.part_path);
    }
  }

  // Collision detection between generated paths and passthrough paths.
  // Generated paths win; passthrough copy is dropped with a warning.
  std::unordered_set<std::string> generated = BuildGeneratedPathSet(
      wb, plan.sheet_paths, flat_tables, plan.pivot_caches, plan.pivot_tables_by_sheet, plan.comments_by_sheet,
      plan.external_links, generated_shared_strings, plan.generated_metadata, !plan.rich_errors.empty());

  std::unordered_set<std::string> kept_paths;
  plan.repaired_drawing_parts.reserve(wb.passthrough_parts().size());
  for (const PassthroughPart& part : wb.passthrough_parts()) {
    if (is_excel_rebuilt_part(part.path)) {
      continue;
    }
    // The relationships of a binary part that is not written would dangle.
    if (const std::string owner = RelsOwner(part.path); !owner.empty() && binary_parts.count(owner) != 0U) {
      continue;
    }
    // A stale external-link body is superseded by the generated one, and a dropped link's part and rels are not
    // written.
    if (regenerated_link_bodies.count(part.path) != 0U) {
      continue;
    }
    // A read `richValueRel` pair is superseded by the regenerated one, and a
    // media part only rich values referenced goes when they no longer do.
    if (rich_value_rels.skipped.count(part.path) != 0U) {
      continue;
    }
    // A retained original of modelled state (a sheet's note drawing) is superseded, not lost.
    if (SupersededByGenerated(part, generated, "ooxml_writer.passthrough_collision", diagnostics)) {
      continue;
    }
    // A workbook read from `.xlsb` still carries that package's binary
    // parts (`xl/styles.bin`, `xl/metadata.bin`, ...). None of them belongs in an
    // OOXML package: the modelled content is re-emitted as XML by the
    // generated parts, and every downstream consumer of
    // `passthrough_kept` — the `<Override>` list, workbook rels and
    // sheet rels — drops with them, so the output matches what saving
    // the same model from an `.xlsx` source produces.
    // A retained original of modelled state (styles, a lifted PivotTable group) is superseded, not lost.
    if (IsXlsbBinaryContentType(EffectiveContentType(wb, part))) {
      // A chartsheet's binary part is written as its converted XML, and a converted metadata part as XML; neither is
      // lost.
      if (part.is_unmodelled() && converted_chartsheets.count(part.path) == 0U &&
          !(plan.converted_metadata.has_value() && part.path == xlsb::kMetadataBinPath)) {
        StructuredLog("ooxml_writer.passthrough_dropped")
            .field("path", part.path)
            .field("content_type", part.content_type)
            .field("reason", std::string_view("xlsb_binary_part"))
            .warn();
        CountDroppedPart(part.path, diagnostics);
      }
      continue;
    }
    if (stale_pivot_parts.count(part.path) != 0U) {
      continue;
    }
    // One OPC part name per package: a later passthrough whose name folds to a kept one is dropped.
    if (!ClaimPassthroughName(part, kept_paths, "ooxml_writer.passthrough_collision", diagnostics)) {
      continue;
    }
    KeepPassthroughPart(part, EffectiveContentType(wb, part), plan.repaired_drawing_parts, plan.passthrough_kept,
                        diagnostics);
  }
  for (const PassthroughPart& part : plan.rich_value_rel_parts) {
    plan.passthrough_kept.push_back(&part);
  }
  plan.passthrough_path_index.reset(plan.passthrough_kept);

  // Build each sheet's rels file once, after passthrough collision handling,
  // so unknown internal relationships can be retained only when their
  // payload is present in the finalized plan. `relationship_count` remains
  // the single source of truth for whether the writer emits the rels part;
  // opaque sheets keep a default-constructed (unused) entry.
  plan.sheet_rels.assign(wb.sheet_count(), SheetRelsResult{});
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    if (IsKeptOpaqueSheet(wb.sheet(i))) {
      continue;
    }
    plan.sheet_rels[i] = BuildSheetRels(wb.sheet(i), plan.tables_by_sheet[i], plan.pivot_tables_by_sheet[i],
                                        plan.comments_by_sheet[i], plan, diagnostics);
  }

  return plan;
}

}  // namespace io
}  // namespace formulon
