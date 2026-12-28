//
// OOXML reader orchestrator. Walks the in-memory package via
// `ZipReader`, dispatches each part to a focused helper module, and
// assembles the resulting Workbook. The per-part logic lives under
// `src/io/ooxml/` (package validation + path normalisation, workbook
// rels, sheet aux rels, external links, pivot cache target resolution)
// and under sibling readers (`sheet_reader`, `cf_reader`, `tables_reader`,
// `sst_reader`, `styles_reader`, `comments_reader`, `pivot_cache_reader`,
// `pivot_table_reader`); this file owns only the read pipeline order
// and the bookkeeping that ties the loaded parts back onto the
// workbook.
//
// Shared-strings (`xl/sharedStrings.xml`) resolution is wired in: the
// SST is loaded ahead of the per-sheet read loop, each sheet queues its
// `(row, col, sst_index)` tuples in a per-sheet `SheetReadContext`, and
// a final resolution pass replaces the placeholder `Text("")` values
// with views into the SST. Styles (`xl/styles.xml`) are parsed into the
// workbook's style table.

#include "io/ooxml_reader.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <cstring>
#include <deque>
#include <memory>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_map>
#include <unordered_set>
#include <utility>
#include <vector>

#include "default_content_type.h"
#include "defined_name.h"
#include "io/cf_merge.h"
#include "io/cf_reader.h"
#include "io/comments_reader.h"
#include "io/defined_names_internal.h"
#include "io/external_link_use.h"
#include "io/metadata_xml.h"
#include "io/ooxml/external_link_reader.h"
#include "io/ooxml/package_rels_reader.h"
#include "io/ooxml/package_validator.h"
#include "io/ooxml/pivot_target_reader.h"
#include "io/ooxml/relationship_xml.h"
#include "io/ooxml/rels_walker.h"
#include "io/ooxml/sheet_aux_rels_reader.h"
#include "io/ooxml/workbook_part_reader.h"
#include "io/ooxml/workbook_rels_reader.h"
#include "io/ooxml/worksheet_metadata_reader.h"
#include "io/ooxml_defs.h"
#include "io/package_reader_common.h"
#include "io/pivot_cache_reader.h"
#include "io/pivot_table_reader.h"
#include "io/rich_value_errors.h"
#include "io/rich_values.h"
#include "io/sax_xml_reader.h"
#include "io/shared_formula_groups.h"
#include "io/sheet_overlay_reader.h"
#include "io/sheet_phonetic.h"
#include "io/sheet_reader.h"
#include "io/sst_reader.h"
#include "io/styles_reader.h"
#include "io/tables_reader.h"
#include "io/threaded_comments_io.h"
#include "io/workbook_kind_ooxml.h"
#include "io/xlsb/chartsheet_records.h"
#include "io/xml_utils.h"
#include "io/xsd_int.h"
#include "io/zip_reader.h"
#include "passthrough_part.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_index.h"
#include "pivot/pivot_table.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "unknown_relationship.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/index_sort.h"
#include "utils/status_macros.h"
#include "utils/strings.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace {

constexpr const char* kReaderContext = "context=ooxml_reader";

// Content type for the binary printer-settings part; the orchestrator
// stamps it onto the passthrough record when it captures a sheet's
// printer-settings bytes (the sheet aux-rels reader only resolves the
// path; the orchestrator owns the round-trip wrapping).
constexpr std::string_view kCtPrinterSettings =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings";

// Encrypted OOXML packages (password-protected .xlsx/.xlsb produced by Excel)
// are wrapped in an OLE/CDFV2 compound-file container, not a ZIP. The container
// begins with the fixed 8-byte signature `D0 CF 11 E0 A1 B1 1A E1`. Without this
// check the bytes reach `ZipReader::open`, which fails with a generic
// "corrupt zip" diagnostic that misleads callers into thinking the file is
// damaged rather than encrypted.
bool IsCdfv2Container(ByteSpan bytes) noexcept {
  static constexpr std::uint8_t kCdfv2Magic[8] = {0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1};
  if (bytes.data == nullptr || bytes.size < sizeof(kCdfv2Magic)) {
    return false;
  }
  return std::memcmp(bytes.data, kCdfv2Magic, sizeof(kCdfv2Magic)) == 0;
}

}  // namespace

namespace internal {

Expected<std::string, Error> ResolveRelativePathForTesting(std::string_view base_dir, std::string_view target) {
  return ooxml::resolve_relative_path(base_dir, target);
}

}  // namespace internal

/// Marks `path` consumed when the archive carries it, so it does not surface as
/// an unknown part.
static void ConsumeIfPresent(const ZipReader& zip, std::string_view path,
                             std::unordered_set<std::string>& consumed_parts) {
  if (zip.has_entry(path)) {
    consumed_parts.emplace(path);
  }
}

/// Reads `target`'s part from `zip`, failing with `code` / `message` and a context of
/// `<context_head> <path_key>=<path>` when the package does not carry it.
static Expected<std::vector<std::uint8_t>, Error> ReadRequiredPart(const ZipReader& zip,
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

/// Adds every `<sheet>` of the workbook to `wb` in document order and returns
/// each sheet's part target (index-aligned with the workbook's sheets).
static Expected<std::vector<ooxml::PartTarget>, Error> ReadSheetList(const pugi::xml_node& sheets_node,
                                                                     const ooxml::WorkbookRels& wb_rels,
                                                                     const std::string& workbook_path, Workbook& wb,
                                                                     std::unordered_set<std::string>& consumed_parts) {
  // Collect (display_name, part_path) per sheet in document order. The
  // sheet's `r:id` attribute resolves to a part path through
  // `sheet_rels`. We need both pieces in sync so the sheet at workbook
  // index `i` is read from `sheet_part_paths[i]`.
  const std::unordered_map<std::string, ooxml::WorkbookRels::SheetTarget>& sheet_rels = wb_rels.sheet_targets;
  std::vector<ooxml::PartTarget> sheet_part_paths;
  for (pugi::xml_node sn = sheets_node.child("sheet"); sn; sn = sn.next_sibling("sheet")) {
    std::string name = attr_text(sn, "name");
    // OOXML requires a non-empty name; treat blank as corrupt rather than
    // silently appending an unnamed sheet (which would round-trip to an
    // invalid workbook).
    if (name.empty()) {
      return make_error(FormulonErrorCode::kIoSheetCorrupt, "workbook.xml: <sheet> with empty name attribute",
                        "context=ooxml_reader part=" + workbook_path);
    }
    // Resolve r:id -> sheet part path. Excel always emits the attribute;
    // accept both the Office-namespaced ("r:id") and the unprefixed
    // ("id") variants because pugixml exposes namespace-prefixed names
    // verbatim and writers in the wild diverge on which one they use.
    std::string rid = ooxml::relationship_ref_id(sn);
    if (rid.empty()) {
      return make_error(FormulonErrorCode::kIoSheetCorrupt, "workbook.xml: <sheet> missing r:id attribute",
                        "context=ooxml_reader part=" + workbook_path);
    }
    auto it = sheet_rels.find(rid);
    if (it == sheet_rels.end()) {
      std::string ctx("context=ooxml_reader part=");
      ctx.append(workbook_path);
      ctx.append(" rid=");
      ctx.append(rid);
      return make_error(FormulonErrorCode::kIoRelationshipBroken,
                        "workbook.xml: r:id has no matching workbook relationship", std::move(ctx));
    }
    // Workbook-side `<sheet state="...">` attribute — Excel records sheet
    // visibility here, not on the worksheet part. All three `ST_SheetState`
    // values are carried across, because `veryHidden` is what keeps a sheet
    // out of Excel's "Unhide" dialog and folding it to `hidden` would put
    // it back within a user's reach. The worksheet-side
    // `<sheetPr><tabHidden/>` form is handled by the per-sheet reader call
    // below; the merge across both paths is OR-style, and only ever
    // strengthens the state the workbook part stated.
    const std::string_view state = sn.attribute("state").value();
    const SheetVisibility workbook_visibility = state == "veryHidden" ? SheetVisibility::kVeryHidden
                                                : state == "hidden"   ? SheetVisibility::kHidden
                                                                      : SheetVisibility::kVisible;
    // Validate the name at the boundary instead of trusting it. Sheet
    // lookup resolves to the first match, so a workbook carrying two
    // sheets whose names Unicode-simple-fold together would answer every reference from
    // one of them and produce a confident wrong number with no ambiguity
    // signal a caller could act on. Excel treats such a file as needing
    // repair rather than opening it; renaming a sheet the author wrote
    // would be a worse repair than refusing the load.
    auto added = wb.add_sheet_validated(name);
    if (!added) {
      std::string ctx("context=ooxml_reader part=");
      ctx.append(workbook_path);
      ctx.append(" sheet=\"").append(name).append("\"");
      return sheet_add_error(std::move(added.error()),
                             "workbook.xml: <sheet> name is invalid or collides with an earlier sheet", std::move(ctx));
    }
    if (workbook_visibility != SheetVisibility::kVisible) {
      wb.sheet(wb.sheet_count() - 1U).mutable_view().set_visibility(workbook_visibility);
    }
    wb.sheet(wb.sheet_count() - 1U).set_source_sheet_id(attr_u32(sn, "sheetId", 0U));
    const ooxml::WorkbookRels::SheetTarget& target = it->second;
    if (target.relationship_type != kRelWorksheet) {
      // Keep non-worksheet sheet types in their original position, but do
      // not feed their incompatible XML through the worksheet reader. The
      // raw part and any descendants remain unconsumed and are captured by
      // the normal passthrough sweep below.
      wb.sheet(wb.sheet_count() - 1U).set_opaque_ooxml_sheet(target.path, target.relationship_type);
    } else if (!target.external) {
      consumed_parts.insert(target.path);
    }
    sheet_part_paths.push_back(target);
  }

  if (sheet_part_paths.empty()) {
    return make_error(FormulonErrorCode::kIoSheetCorrupt, "workbook.xml: empty <sheets> list",
                      "context=ooxml_reader part=" + workbook_path);
  }

  return sheet_part_paths;
}

/// Loads the shared strings, persons, styles and external-link parts, marking
/// each consumed. Returns the shared-string table for the later reference pass.
static Expected<SharedStringTable, Error> ReadWorkbookAuxParts(ZipReader& zip, const pugi::xml_node& wb_root,
                                                               ooxml::WorkbookRels& wb_rels, Workbook& wb,
                                                               std::unordered_set<std::string>& consumed_parts) {
  std::deque<std::string>& result_text_storage = wb.mutable_text_storage();

  // 4a. Shared strings — must load BEFORE the sheet read loop because
  // the sheet reader queues `(row, col, sst_index)` tuples that we
  // resolve after the loop. The relationship is optional; a workbook
  // with no text-via-SST cells legally omits it. A relationship whose part
  // is missing or External reads as no part, as the .xlsb reader reads it.
  SharedStringTable sst;
  if (ooxml::has_part(zip, wb_rels.sst)) {
    ASSIGN_OR_RETURN(auto sst_bytes, zip.read_entry(wb_rels.sst.path));
    ASSIGN_OR_RETURN(auto sst_or, read_shared_strings(std::move(sst_bytes), result_text_storage));
    sst = std::move(sst_or);
    consumed_parts.insert(wb_rels.sst.path);
  }
  // Always swallow the canonical SST path if present in the archive,
  // even when no relationship pointed to it (some writers emit the part
  // via Override only). This keeps `unknown_parts` from surfacing it.
  ConsumeIfPresent(zip, "xl/sharedStrings.xml", consumed_parts);

  // The calculation chain and the volatile dependencies are stale after any
  // edit, Excel rebuilds them when absent, and neither writer writes them.
  // Their parts and workbook relationships are consumed, not passed through.
  for (const ooxml::PartTarget& part : wb_rels.rebuilt_parts) {
    if (ooxml::has_part(zip, part)) {
      consumed_parts.insert(part.path);
    }
  }
  ConsumeIfPresent(zip, kCalcChainXmlPath, consumed_parts);
  ConsumeIfPresent(zip, kVolatileDependenciesXmlPath, consumed_parts);

  // Persons: the person list the sheets' threaded comments name. The part
  // is model-owned, so its relationship leaves the unknown list with it.
  for (auto it = wb_rels.unknown_rels.begin(); it != wb_rels.unknown_rels.end(); ++it) {
    if (it->type != kRelPerson || it->target_external || !zip.has_entry(it->target)) {
      continue;
    }
    ASSIGN_OR_RETURN(auto pb, zip.read_entry(it->target));
    ASSIGN_OR_RETURN(auto persons, read_persons(pb));
    wb.mutable_persons() = std::move(persons);
    consumed_parts.insert(it->target);
    wb_rels.unknown_rels.erase(it);
    break;
  }

  // 4b. Styles. Mark consumed regardless of whether the rel was present,
  // mirroring the SST treatment above; a missing or External part reads as none.
  if (ooxml::has_part(zip, wb_rels.styles)) {
    ASSIGN_OR_RETURN(auto styles_bytes, zip.read_entry(wb_rels.styles.path));
    ASSIGN_OR_RETURN(auto styles, read_styles(styles_bytes));
    wb.set_styles(std::move(styles));
    consumed_parts.insert(wb_rels.styles.path);
  }
  ConsumeIfPresent(zip, "xl/styles.xml", consumed_parts);

  // 4c. External links. Joins `<externalReferences>` against the
  // workbook rels and the per-link rels files. Loaded before any formula,
  // because ingestion spells each `[N]` from these records and appends a
  // record for a book none of them matches. The body parts continue to
  // round-trip through `passthrough_parts()`; only the per-link rels files
  // are marked as consumed (their content is regenerated by the writer from
  // the captured records). Missing parts and successfully-read malformed XML
  // remain failure-tolerant, while extraction failures are returned
  // unchanged.
  {
    auto ext_or = ooxml::load_external_links(zip, wb_root, wb_rels);
    if (!ext_or) {
      return std::move(ext_or.error());
    }
    ooxml::ExternalLinkLoadResult ext = ext_or.take();
    for (const std::string& rels_path : ext.consumed_rels_paths) {
      consumed_parts.insert(rels_path);
    }
    wb.set_external_links(std::move(ext.records));
  }

  return sst;
}

namespace {

/// A pivot table part a sheet relates, attached once the caches are read.
struct PendingPivotTable {
  std::size_t sheet = 0;
  UnknownRelationship rel;
  /// The table, or empty when the part's content could not be read.
  std::optional<pivot::PivotTable> table;
  /// For an unread table: the cache definition its own rels name, which is then left unmodelled too.
  ooxml::PartTarget definition;
};

/// True for an error a pivot part reader returns for the part's own content, which leaves the pivot unmodelled
/// rather than failing the load. Package-layer errors and resource limits are not among them.
bool IsPivotContentError(const Error& error) {
  return error.code == FormulonErrorCode::kIoXmlParse || error.code == FormulonErrorCode::kIoContentTypeInvalid ||
         error.code == FormulonErrorCode::kIoSheetCorrupt;
}

constexpr std::string_view kXlsxFormat = "xlsx";

}  // namespace

/// Pivot tables anchored on this sheet, read now and attached after the
/// workbook-level caches. A table whose content cannot be read is queued
/// without a model, naming the cache it would have drawn from.
static Expected<void, Error> QueueSheetPivotTables(ZipReader& zip, const pugi::xml_document& sheet_rels_doc,
                                                   const std::string& sheet_dir, const std::string& sheet_head,
                                                   std::size_t i, std::vector<PendingPivotTable>& pending_pivots,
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
      log_pivot_part_skipped(kXlsxFormat, rel.target, pt.error().message, diagnostics);
      ASSIGN_OR_RETURN(pending.definition, ooxml::load_pivot_table_cache_definition_target(zip, rel.target));
    } else {
      return std::move(pt.error());
    }
    pending.rel = std::move(rel);
    pending_pivots.push_back(std::move(pending));
  }
  return Expected<void, Error>::Ok();
}

/// Loads the parts a worksheet's own rels file points at (tables, pivot tables,
/// printer settings, threaded comments, comments / VML, drawing). Table and pivot
/// resolution run before the auxiliary pass so error precedence is stable. Pivot
/// tables are queued in `pending_pivots`, to be attached once the caches are read.
static Expected<void, Error> ReadSheetRelParts(ZipReader& zip, Workbook& wb, std::size_t i,
                                               const std::string& sheet_path, const pugi::xml_document& sheet_doc,
                                               std::unordered_set<std::string>& consumed_parts,
                                               std::vector<PassthroughPart>& extra_passthrough_parts,
                                               std::vector<TableMetadata>& tables_metadata,
                                               std::vector<PendingPivotTable>& pending_pivots,
                                               ReadDiagnostics* diagnostics) {
  const std::string sheet_rels_path = ooxml::rels_path_for_part(sheet_path);
  if (!zip.has_entry(sheet_rels_path)) {
    return Expected<void, Error>::Ok();
  }
  const std::string sheet_dir = ooxml::dir_of(sheet_path);
  const std::string sheet_head = "context=ooxml_reader sheet_index=" + std::to_string(i);
  pugi::xml_document sheet_rels_doc;
  RETURN_IF_ERROR(
      ooxml::load_relationship_document(zip, sheet_rels_path, "sheet rels", "ooxml_reader", &sheet_rels_doc));
  ASSIGN_OR_RETURN(auto targets, ooxml::collect_sheet_table_targets(sheet_rels_doc, sheet_dir));
  consumed_parts.insert(sheet_rels_path);
  for (const ooxml::PartTarget& table_part : targets) {
    ASSIGN_OR_RETURN(auto table_bytes,
                     ReadRequiredPart(zip, table_part, FormulonErrorCode::kIoRelationshipBroken,
                                      "table: rel target missing from package", sheet_head, "table_path"));
    ASSIGN_OR_RETURN(auto table, read_table(table_bytes, i, diagnostics));
    tables_metadata.push_back(std::move(table));
    consumed_parts.insert(table_part.path);
  }

  RETURN_IF_ERROR(QueueSheetPivotTables(zip, sheet_rels_doc, sheet_dir, sheet_head, i, pending_pivots, diagnostics));

  // Hyperlink / comments / VML auxiliary parts. Missing entries are
  // simply empty in the result. The worksheet body's own `<legacyDrawing>`
  // element (comment geometry) names which `kRelVmlDrawing`
  // relationship is the modelled comment-VML slot, distinguishing it
  // from a second `<legacyDrawingHF>` (header/footer image)
  // relationship the sheet may also carry.
  const std::string legacy_drawing_body_rid =
      ooxml::relationship_ref_id(sheet_doc.child("worksheet").child("legacyDrawing"));
  ASSIGN_OR_RETURN(auto aux_or, ooxml::collect_sheet_aux_rels(sheet_rels_doc, sheet_dir, legacy_drawing_body_rid));
  const ooxml::SheetAuxRels& aux = aux_or;
  wb.sheet(i).set_unknown_relationships(aux.unknown_rels);
  // Stitch each hyperlink's `target` from the rels lookup.
  apply_hyperlink_rels(wb.sheet(i).mutable_hyperlinks(), aux.hyperlink_rid_to_target);

  if (ooxml::has_part(zip, aux.printer_settings)) {
    SheetPrintSettings& print = wb.sheet(i).mutable_print_settings();
    if (print.printer_settings_rid.empty()) {
      print.printer_settings_rid = aux.printer_settings_rid;
    }
    print.printer_settings_path = aux.printer_settings.path;
    ASSIGN_OR_RETURN(auto pb, zip.read_entry(aux.printer_settings.path));
    PassthroughPart part;
    part.path = aux.printer_settings.path;
    part.content_type = std::string(kCtPrinterSettings);
    part.bytes = std::move(pb);
    extra_passthrough_parts.push_back(std::move(part));
    consumed_parts.insert(aux.printer_settings.path);
  }

  // Threaded comments load before the legacy comments part so the
  // thread stubs in it can be told apart from notes.
  if (ooxml::has_part(zip, aux.threaded_comments)) {
    ASSIGN_OR_RETURN(auto tb, zip.read_entry(aux.threaded_comments.path));
    ASSIGN_OR_RETURN(auto threads, read_threaded_comments(tb));
    wb.sheet(i).mutable_threaded_comments() = std::move(threads);
    consumed_parts.insert(aux.threaded_comments.path);
  }

  // Comments part: load + attach. The VML drawing companion is
  // intentionally NOT consumed here so the bytes flow through the
  // unknown-parts passthrough mechanism unchanged; the anchors it was
  // read with let the writer tell whether those bytes are still current.
  // The drawing's other shapes (form controls) are kept even on a sheet
  // without notes, so a note added later regenerates the drawing with them.
  std::vector<std::uint8_t> vml_bytes;
  const std::string vml_path = aux.vml.external ? std::string() : aux.vml.path;
  if (ooxml::has_part(zip, aux.vml)) {
    ASSIGN_OR_RETURN(vml_bytes, zip.read_entry(aux.vml.path));
    wb.sheet(i).set_comment_vml_extra_xml(
        vml_non_note_shapes(std::string_view(reinterpret_cast<const char*>(vml_bytes.data()), vml_bytes.size())));
  }
  if (ooxml::has_part(zip, aux.comments)) {
    ASSIGN_OR_RETURN(auto cb, zip.read_entry(aux.comments.path));
    std::vector<std::string> authors;
    ASSIGN_OR_RETURN(auto comments, read_comments(cb, &authors));
    drop_thread_stubs(comments, wb.sheet(i).threaded_comments());
    if (!vml_bytes.empty()) {
      apply_vml_note_shapes(std::string_view(reinterpret_cast<const char*>(vml_bytes.data()), vml_bytes.size()),
                            comments);
    }
    wb.sheet(i).mutable_comments() = std::move(comments);
    authors.erase(
        std::remove_if(authors.begin(), authors.end(), [](const std::string& a) { return is_thread_stub_author(a); }),
        authors.end());
    wb.sheet(i).set_comment_authors(std::move(authors));
    wb.sheet(i).set_comment_vml_path(vml_path);
    wb.sheet(i).set_comment_vml_shapes(wb.sheet(i).comment_shapes());
    consumed_parts.insert(aux.comments.path);
  } else if (!wb.sheet(i).comment_vml_extra_xml().empty()) {
    // Form controls without notes: the drawing is still the sheet's
    // legacy drawing, and its bytes stay current until a note is added.
    wb.sheet(i).set_comment_vml_path(vml_path);
  }

  // Drawing (DrawingML) reference. The reader does not model the
  // drawing part; it records the target path so the writer can
  // re-emit the `<drawing>` element and its sheet-rels relationship.
  // The part body, its own rels, and any anchored media round-trip
  // through the Default-typed passthrough capture below.
  if (!aux.drawing.path.empty() && !aux.drawing.external) {
    wb.sheet(i).set_drawing_rel_target(aux.drawing.path);
  }
  return Expected<void, Error>::Ok();
}

/// Loads the workbook's `<pivotCaches>` (definition and records parts) into `wb`
/// and queues caches named only from an extension as plain unknown relationships.
/// A cache whose content cannot be read, or that an unread pivot table draws
/// from, is left unmodelled: its parts pass through, its relationship stays a
/// plain one and its entry is kept on `wb` for the writer to list again. The
/// paths of its definition and records parts are added to `group_parts`.
static Expected<void, Error> ReadPivotCaches(ZipReader& zip, const pugi::xml_node& wb_root,
                                             ooxml::WorkbookRels& wb_rels, const std::string& workbook_path,
                                             Workbook& wb, std::unordered_set<std::string>& consumed_parts,
                                             const std::vector<PendingPivotTable>& pending_pivots,
                                             std::unordered_set<std::string>& group_parts,
                                             ReadDiagnostics& diagnostics) {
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
      skipped = read.error().message;
    } else {
      cache = std::move(read.value());
      if (!records_path.empty()) {
        if (auto rec_status =
                read_pivot_cache_records(std::move(rec_bytes), *cache, kMaxPivotCacheRecordCells, wb.date1904());
            !rec_status) {
          if (!IsPivotContentError(rec_status.error())) {
            return std::move(rec_status.error());
          }
          log_pivot_part_skipped(kXlsxFormat, records_path, rec_status.error().message, &diagnostics);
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

/// Attaches each queued pivot table whose cache is not left unmodelled to its
/// sheet, consuming its part and rels. Any other table stays passthrough, its
/// sheet relationship kept as a plain one; one drawing from an unmodelled
/// cache in `group_parts` joins that group there.
static void AttachPivotTables(ZipReader& zip, Workbook& wb, std::vector<PendingPivotTable>& pending_pivots,
                              std::unordered_set<std::string>& consumed_parts,
                              std::unordered_set<std::string>& group_parts, ReadDiagnostics& diagnostics) {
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

/// Tags each part of an unmodelled pivot group, the relationships part of each included.
static void MarkUnmodelledPivotParts(const std::unordered_set<std::string>& group_parts,
                                     std::vector<PassthroughPart>& parts) {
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

/// Captures every part the reader did not consume so the writer can re-emit it:
/// unmodelled `<Override>` parts with their content type, then the remaining
/// archive entries (Default-typed) with an empty one.
static Expected<std::vector<PassthroughPart>, Error> CollectUnknownParts(
    ZipReader& zip, const std::vector<ooxml::OverrideEntry>& override_part_entries,
    std::vector<PassthroughPart>& extra_passthrough_parts, const std::unordered_set<std::string>& consumed_parts,
    RichValueSet& rich_values) {
  std::vector<PassthroughPart> unknown_parts;
  unknown_parts.reserve(override_part_entries.size() + extra_passthrough_parts.size());
  std::unordered_set<std::string> captured;
  captured.reserve(override_part_entries.size() + extra_passthrough_parts.size());
  for (const ooxml::OverrideEntry& entry : override_part_entries) {
    if (consumed_parts.find(entry.part_name) != consumed_parts.end()) {
      continue;
    }
    // Refuse to carry a hostile part name through passthrough: re-emitting
    // a `../` or absolute-shaped name would hand a downstream extractor a
    // zip-slip primitive on the round-tripped package.
    if (!ooxml::is_safe_part_name(entry.part_name)) {
      return make_error(FormulonErrorCode::kIoZipSlip, "Override part name escapes package root; refusing to load",
                        "context=ooxml_reader part=" + entry.part_name);
    }
    // Read the bytes once. Failures here are propagated as ZIP errors;
    // the part was advertised in `[Content_Types].xml`, so if miniz
    // cannot extract it the package itself is corrupt.
    if (!zip.has_entry(entry.part_name)) {
      // Override referenced a part that does not exist in the archive.
      // We treat this as "nothing to passthrough" rather than fail: the
      // part is missing and there's no way to round-trip it. A future
      // bundle may surface a structured warning.
      continue;
    }
    ASSIGN_OR_RETURN(auto part_bytes, take_package_part(zip, rich_values, entry.part_name));
    PassthroughPart part;
    part.path = entry.part_name;
    part.content_type = entry.content_type;
    part.bytes = std::move(part_bytes);
    unknown_parts.push_back(std::move(part));
    captured.insert(entry.part_name);
  }
  for (PassthroughPart& part : extra_passthrough_parts) {
    if (captured.insert(part.path).second) {
      unknown_parts.push_back(std::move(part));
    }
  }

  // Sweep every remaining archive entry the reader neither modelled nor
  // already captured as an Override passthrough. These are Default-typed
  // parts declared only via `<Default Extension>` — vbaProject.bin,
  // xl/media/* images, xl/drawings/* (bodies + their rels), VML
  // companions, and so on. Without this, real Excel-authored .xlsm /
  // .xlsx packages silently lose macros, images, shapes, and note
  // geometry on the first round-trip. Captured with an empty content
  // type; the writer relies on the round-tripped `<Default>` entries.
  for (const std::string& name : zip.list_entries()) {
    // Directory markers and empty names are not parts.
    if (name.empty() || name.back() == '/') {
      continue;
    }
    // Same zip-slip guard as the Override sweep: a Default-typed archive
    // entry with a traversal-shaped name must not be round-tripped.
    if (!ooxml::is_safe_part_name(name)) {
      return make_error(FormulonErrorCode::kIoZipSlip, "archive entry name escapes package root; refusing to load",
                        "context=ooxml_reader part=" + name);
    }
    if (consumed_parts.find(name) != consumed_parts.end()) {
      continue;
    }
    if (!captured.insert(name).second) {
      continue;
    }
    ASSIGN_OR_RETURN(auto part_bytes, take_package_part(zip, rich_values, name));
    PassthroughPart part;
    part.path = name;
    // Empty content type: the part is Default-typed, so the writer
    // must not emit a per-part `<Override>` for it.
    part.bytes = std::move(part_bytes);
    unknown_parts.push_back(std::move(part));
  }

  return unknown_parts;
}

/// Replaces each queued shared-string cell's `Text("")` placeholder with a
/// view into its SST entry. `Sheet::set_cell_cached_value_borrowed` is used
/// directly: these cells are pure data and the workbook has no live
/// dep-graph state to dirty. An index past the table, which Excel refuses,
/// leaves a blank cell. `*resolved` receives the number of cells set.
static void ResolveSharedStrings(Workbook& wb, const std::vector<SheetReadContext>& sheet_contexts,
                                 const SharedStringTable& sst, std::uint32_t* resolved) {
  for (std::size_t i = 0; i < sheet_contexts.size(); ++i) {
    const SheetReadContext& sctx = sheet_contexts[i];
    Sheet& sheet = wb.sheet(i);
    for (const auto& triple : sctx.pending_sst_cells) {
      const std::uint32_t row = std::get<0>(triple);
      const std::uint32_t col = std::get<1>(triple);
      const std::uint32_t idx = std::get<2>(triple);
      if (idx >= sst.entries.size()) {
        sheet.set_cell_cached_value_borrowed(row, col, Value::blank());
        continue;
      }
      sheet.set_cell_cached_value_borrowed(row, col, Value::text(sst.entries[idx]));
      // Propagate any <rPh> annotation from the SST entry onto the cell
      // so PHONETIC() can surface the kana over the characters it
      // covers, and the entry's `<phoneticPr>` even without runs. The SST
      // reader keeps its phonetic tables parallel to `entries`; an entry
      // with neither leaves the cell's phonetic state untouched. Several
      // cells may share one `<si>`, so the runs are copied rather than
      // moved out.
      if (idx < sst.phonetic_for_entries.size() &&
          (!sst.phonetic_for_entries[idx].empty() || sst.phonetic_pr_present_for_entries[idx])) {
        if (!sst.phonetic_for_entries[idx].empty()) {
          sheet.set_cell_phonetic_runs(row, col, sst.phonetic_for_entries[idx]);
        }
        sheet.set_cell_phonetic_props(row, col, sst.phonetic_props_for_entries[idx],
                                      sst.phonetic_pr_present_for_entries[idx]);
      }
      ++*resolved;
    }
  }
}

/// Consumes `xl/metadata.xml` and the rich values into `*set` when every part
/// reads (`read_rich_value_parts`), no sheet is kept opaque and no external
/// link carries `vm=`; their workbook relationships go with them, and the
/// writer regenerates the parts. `richValueRel` with its rels, the
/// supporting-property bags and `richStyles` stay passthrough. Otherwise every
/// part stays passthrough and the metadata part's value entries are counted.
static RichValueConsumption ConsumeRichValueParts(ZipReader& zip, const Workbook& wb, RichValueSet* set,
                                                  std::unordered_set<std::string>& consumed_parts,
                                                  std::vector<UnknownRelationship>& unknown_rels) {
  constexpr std::string_view kMetadata = "xl/metadata.xml";
  constexpr std::string_view kExternalLinks = "xl/externalLinks/";
  RichValueConsumption out;
  if (!zip.has_entry(kMetadata)) {
    return out;
  }
  bool consumable = true;
  for (std::size_t i = 0; consumable && i < wb.sheet_count(); ++i) {
    consumable = !wb.sheet(i).is_opaque_ooxml_sheet();
  }
  for (const std::string& name : zip.list_entries()) {
    if (consumable && strings::starts_with(name, kExternalLinks)) {
      auto bytes = zip.read_entry(name);
      consumable =
          bytes &&
          std::string_view(reinterpret_cast<const char*>(bytes.value().data()), bytes.value().size()).find(" vm=\"") ==
              std::string_view::npos;
    }
  }
  RichValueSource source;
  load_rich_value_source(zip, kMetadata, unknown_rels, &source);
  if (consumable) {
    RichValueRead read = read_rich_value_parts(source.package);
    out.consumed = commit_rich_value_read(read, source.parts, set, consumed_parts, unknown_rels);
  }
  if (!out.consumed && source.package.metadata != nullptr) {
    out.verbatim_value_entries = parse_metadata_xml(*source.package.metadata).value_entries;
  }
  return out;
}

/// A formula is a dynamic-array formula exactly when its `cm=` names the
/// XLDAPR entry of `xl/metadata.xml`; any other (a legacy CSE block, an
/// implicit-intersection formula) keeps its legacy meaning.
static void MarkLoadedDynamicArrays(ZipReader& zip, Workbook& wb, const std::vector<SheetReadContext>& sheet_contexts) {
  std::uint32_t xldapr = 0U;
  if (zip.has_entry("xl/metadata.xml")) {
    if (auto metadata = zip.read_entry("xl/metadata.xml"); metadata) {
      xldapr = xldapr_cell_metadata_index(metadata.value());
    }
  }
  for (std::size_t i = 0; i < sheet_contexts.size(); ++i) {
    mark_sheet_dynamic_arrays(wb, i, xldapr, sheet_contexts[i].cell_metadata);
  }
}

/// Records on each opaque sheet's verbatim part the shared-string items its `t="s"` cells name in the source table, so
/// a save keeps those indices naming the same text whatever the model's cells hold by then.
static void RecordOpaqueSheetStrings(const Workbook& wb, const SharedStringTable& sst,
                                     std::vector<PassthroughPart>& parts) {
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    const std::string& path = wb.sheet(i).opaque_ooxml_part_path();
    if (path.empty() || !strings::ends_with(path, ".xml")) {
      continue;
    }
    const auto part =
        std::find_if(parts.begin(), parts.end(), [&path](const PassthroughPart& p) { return p.path == path; });
    pugi::xml_document doc;
    if (part == parts.end() || !load_xml_part(doc, part->bytes, "ooxml_reader", path, kNsSpreadsheetMl)) {
      continue;
    }
    PassthroughSharedStringRecorder recorder(sst.entries, sst.phonetic_for_entries, sst.phonetic_props_for_entries,
                                             sst.phonetic_pr_present_for_entries);
    for (const pugi::xml_node row : doc.document_element().child("sheetData").children("row")) {
      for (const pugi::xml_node c : row.children("c")) {
        std::uint32_t index = 0;
        if (std::string_view(c.attribute("t").value()) == "s" && parse_xsd_nonneg_int(c.child_value("v"), &index)) {
          recorder.note(index);
        }
      }
    }
    part->shared_strings = recorder.take();
  }
}

/// Reads an opaque sheet's cached state: a chartsheet's drawing link, or a macrosheet's cached cell values.
/// The raw part stays unconsumed so it flows into passthrough.
static Expected<void, Error> ReadOpaqueSheet(ZipReader& zip, Workbook& wb, std::size_t i,
                                             const ooxml::PartTarget& sheet_part, SheetReadContext& sheet_ctx,
                                             std::deque<std::string>& result_text_storage,
                                             ReadDiagnostics& diagnostics) {
  const std::string& sheet_path = sheet_part.path;
  // Ensure the relationship does not silently become dangling. The raw
  // part stays unconsumed so it (and its own rels/dependencies) flows
  // into passthrough unchanged.
  if (!ooxml::has_part(zip, sheet_part)) {
    std::string ctx("context=ooxml_reader opaque_sheet_path=");
    ctx.append(sheet_path);
    return make_error(FormulonErrorCode::kIoSheetCorrupt, "opaque sheet part missing from package", std::move(ctx));
  }
  if (wb.sheet(i).kind() == SheetKind::kChartsheet) {
    ASSIGN_OR_RETURN(const auto chartsheet_bytes, zip.read_entry(sheet_path));
    xlsb::apply_chartsheet_part(
        std::string_view(reinterpret_cast<const char*>(chartsheet_bytes.data()), chartsheet_bytes.size()), wb.sheet(i));
  }
  if (wb.sheet(i).kind() == SheetKind::kMacrosheet) {
    // The part stays unconsumed; only its cached cell values are read.
    ASSIGN_OR_RETURN(auto macro_bytes, zip.read_entry(sheet_path));
    pugi::xml_document macro_doc;
    RETURN_IF_ERROR(load_xml_part_inplace(macro_doc, macro_bytes, "ooxml_reader", "macrosheet*.xml", kNsSpreadsheetMl));
    sheet_ctx.cached_values_only = true;
    RETURN_IF_ERROR(read_sheet_data(macro_doc, i, wb, sheet_ctx, result_text_storage, &diagnostics));
  }
  return Expected<void, Error>::Ok();
}

/// Reads one ordinary worksheet part: cells (DOM or SAX by `sax_threshold`), non-cell metadata, then its
/// relationship-linked parts.
static Expected<void, Error> ReadWorksheetPart(
    ZipReader& zip, Workbook& wb, std::size_t i, const ooxml::PartTarget& sheet_part, std::size_t sax_threshold,
    SheetReadContext& sheet_ctx, std::deque<std::string>& result_text_storage, ReadDiagnostics& diagnostics,
    std::unordered_set<std::string>& consumed_parts, std::vector<PassthroughPart>& extra_passthrough_parts,
    std::vector<TableMetadata>& tables_metadata, std::vector<PendingPivotTable>& pending_pivots) {
  // A relationship resolving to a path the package does not contain is a
  // structural error, not a skip: a missing sheet part is data loss.
  const std::string& sheet_path = sheet_part.path;
  ASSIGN_OR_RETURN(auto sheet_bytes_or,
                   ReadRequiredPart(zip, sheet_part, FormulonErrorCode::kIoSheetCorrupt,
                                    "sheet part missing from package", kReaderContext, "sheet_path"));
  // Bound to a mutable reference because the DOM path below parses it
  // in place; nothing else in this iteration reads the sheet bytes
  // after that point, and `sheet_bytes_or` outlives `sheet_doc`.
  std::vector<std::uint8_t>& sheet_bytes = sheet_bytes_or;
  // Choose the read path by raw XML size: small sheets stay on the
  // pugixml DOM path (familiar code, well-validated); large sheets
  // (>= `kSaxThresholdBytes`) stream through the SAX scanner so a
  // 1M-cell worksheet does not need to materialise as a DOM in
  // memory. Both paths produce identical Workbook output.
  //
  // Whether the SAX path is compiled in at all is a compile-time
  // decision: on WASM `kSaxThresholdBytes` is `SIZE_MAX` (see
  // `sheet_reader.h`) so the branch is statically dead and the linker
  // removes the streaming scanner entirely — saving ~17 KiB of `.wasm`.
  // The `if constexpr` makes the elimination explicit so it is robust
  // under -O0 / -Og too. The *runtime* threshold is `sax_threshold`
  // (defaults to `kSaxThresholdBytes`; tests inject a tiny value).
  constexpr bool kSaxEnabled = kSaxThresholdBytes != static_cast<std::size_t>(-1);
  bool sax_used = false;
  SheetDataSpan sheet_data;
  if constexpr (kSaxEnabled) {
    if (sheet_bytes.size() >= sax_threshold) {
      ByteSpan sheet_span{sheet_bytes.data(), sheet_bytes.size()};
      auto rs = read_sheet_data_sax(sheet_span, i, wb, sheet_ctx, result_text_storage, &diagnostics,
                                    kMaxSheetLoadCellBytes, &sheet_data);
      if (!rs) {
        return std::move(rs.error());
      }
      sax_used = true;
    }
  }
  // Parse the worksheet's non-cell metadata (siblings of <sheetData>)
  // from a DOM. On the DOM path this is the full sheet DOM the cell
  // reader already consumed; on the SAX path we parse a lightweight
  // shell with <sheetData> stripped so the streamed cell tree is never
  // materialised — recovering conditional formats, view / layout,
  // merges, hyperlinks, data validations, protection, and print
  // settings the streamed cell tree does not carry. Row overrides
  // (<row ht=/hidden=>) live inside <sheetData> and stay DOM-only.
  //
  // Both parses below are in place: the DOM aliases the buffer it was
  // built from instead of pugixml holding a second full-size copy,
  // which is what made a large sheet cost twice its own size to open.
  // The buffers are single-use — the shell is built here and read
  // nowhere else, `sheet_bytes` is dead once the cell reader has run.
  // `shell` is declared ahead of `sheet_doc` so it is destroyed after
  // it; `sheet_bytes_or` already sits further out for the same reason.
  std::vector<std::uint8_t> shell;
  pugi::xml_document sheet_doc;
  if (sax_used) {
    shell = ooxml::build_worksheet_shell_bytes(sheet_bytes, sheet_data.children_begin, sheet_data.children_end);
    RETURN_IF_ERROR(
        load_xml_part_inplace(sheet_doc, shell, "ooxml_reader", "sheet*.xml (metadata shell)", kNsSpreadsheetMl));
  } else {
    RETURN_IF_ERROR(load_xml_part_inplace(sheet_doc, sheet_bytes, "ooxml_reader", "sheet*.xml", kNsSpreadsheetMl));
    auto rs = read_sheet_data(sheet_doc, i, wb, sheet_ctx, result_text_storage, &diagnostics);
    if (!rs) {
      return std::move(rs.error());
    }
  }
  RETURN_IF_ERROR(ooxml::apply_worksheet_metadata(sheet_doc, i, wb, &diagnostics));
  // Both axes are final only now, so loaded explicit defaults are resolved here.
  wb.sheet(i).apply_blank_slot_rule();

  RETURN_IF_ERROR(ReadSheetRelParts(zip, wb, i, sheet_path, sheet_doc, consumed_parts, extra_passthrough_parts,
                                    tables_metadata, pending_pivots, &diagnostics));
  // A `<pageSetup r:id>` whose printer-settings part was not read links nothing.
  SheetPrintSettings& print = wb.sheet(i).mutable_print_settings();
  if (print.printer_settings_path.empty()) {
    print.printer_settings_rid.clear();
  }
  return Expected<void, Error>::Ok();
}

/// Ingests each table column's stored formulas and hands the tables to the workbook.
static void AdoptTables(Workbook& wb, std::vector<TableMetadata>& tables_metadata, ExcelHost host) {
  for (TableMetadata& table : tables_metadata) {
    for (TableColumn& column : table.columns) {
      for (std::string* text : {&column.calculated_column_formula, &column.totals_row_formula}) {
        if (!text->empty()) {
          *text = wb.ingest_stored_table_formula(*text, Workbook::FormulaSource::kEntered, host);
        }
      }
    }
  }
  wb.set_tables(std::move(tables_metadata));
}

/// Restores the rich values the file saved onto each sheet's cells, when their parts are consumed.
static void RestoreSavedRichValues(ZipReader& zip, Workbook& wb, const std::vector<SheetReadContext>& sheet_contexts,
                                   RichValueSet& rich_values, std::vector<DeferredSpillAnchor>& deferred_spill_anchors,
                                   std::unordered_set<std::string>& consumed_parts,
                                   std::vector<UnknownRelationship>& unknown_rels) {
  const RichValueConsumption consumption = ConsumeRichValueParts(zip, wb, &rich_values, consumed_parts, unknown_rels);
  if (consumption.consumed) {
    rich_values.zip = &zip;
    for (std::size_t i = 0; i < sheet_contexts.size(); ++i) {
      const std::vector<RichErrorCell> error_cells =
          restore_opaque_rich_values(wb, i, sheet_contexts[i].value_metadata, rich_values);
      restore_rich_error_cells(wb, i, error_cells, rich_values.errors, &deferred_spill_anchors);
    }
  } else if (consumption.verbatim_value_entries.has_value()) {
    for (std::size_t i = 0; i < sheet_contexts.size(); ++i) {
      restore_verbatim_vms(wb, i, sheet_contexts[i].value_metadata, *consumption.verbatim_value_entries);
    }
  }
}

/// Reads `<definedNames>`, folds built-in spellings for the load locale and installs the names with their
/// formulas ingested. Returns the folds for the later cell-formula respelling.
static Expected<std::vector<LoadedNameFold>, Error> LoadDefinedNames(const pugi::xml_document& wb_doc,
                                                                     const ooxml::WorkbookRels& wb_rels, Workbook& wb,
                                                                     const ReadOptions& options,
                                                                     ReadDiagnostics& diagnostics) {
  const bool has_macro_sheet =
      std::any_of(wb_rels.sheet_targets.begin(), wb_rels.sheet_targets.end(),
                  [](const auto& rel) { return strings::ends_with(rel.second.relationship_type, "Macrosheet"); });
  ASSIGN_OR_RETURN(auto defined_names, read_defined_names(wb_doc, has_macro_sheet, &diagnostics));
  // A name spelled like a built-in in the load locale opens as that built-in.
  std::vector<LoadedNameFold> name_folds = wb.fold_loaded_builtin_names(defined_names, load_locale(wb, options));
  for (DefinedName& entry : defined_names) {
    entry.formula = wb.ingest_stored_formula(entry.formula, Workbook::FormulaSource::kEntered,
                                             Workbook::UnknownQualifierBinding::kBind, load_host(wb, options));
  }
  wb.set_defined_names(std::move(defined_names));
  return name_folds;
}

// Shared implementation behind the public `read_ooxml` and the test-only
// threshold-injection seam. `sax_threshold` is the byte size at or above
// which a sheet routes through the streaming SAX scanner instead of the
// pugixml DOM; production passes `kSaxThresholdBytes`, tests pass a tiny
// value to force the SAX branch on ordinary-size sheets.
static Expected<OoxmlReadResult, Error> ReadOoxmlWithThreshold(ByteSpan bytes, std::size_t sax_threshold,
                                                               const ReadOptions& options) {
  ReadDiagnostics diagnostics;
  // Surface a precise "encrypted" diagnostic before the ZIP layer reports the
  // CDFV2 container as a corrupt archive.
  if (IsCdfv2Container(bytes)) {
    return make_error(FormulonErrorCode::kIoZipEncrypted,
                      "package is an encrypted OLE/CDFV2 container; decrypt before loading", kReaderContext);
  }
  ZipReader zip;
  {
    auto open_result = zip.open(bytes);
    if (!open_result) {
      return std::move(open_result.error());
    }
  }

  // 1. [Content_Types].xml — sanity check + listing for unknown_parts.
  if (!zip.has_entry("[Content_Types].xml")) {
    return make_error(FormulonErrorCode::kIoContentTypeInvalid, "[Content_Types].xml: missing from package",
                      kReaderContext);
  }
  ASSIGN_OR_RETURN(auto ct_bytes_or, zip.read_entry("[Content_Types].xml"));
  const std::vector<std::uint8_t>& ct_bytes = ct_bytes_or;
  ASSIGN_OR_RETURN(auto content_types_or, ooxml::parse_content_types(ct_bytes, &diagnostics));
  ooxml::ContentTypesInfo content_types = std::move(content_types_or);
  const WorkbookKind workbook_kind = content_types.workbook_kind;
  std::vector<ooxml::OverrideEntry> override_part_entries = std::move(content_types.overrides);
  std::vector<DefaultContentType> default_content_types = std::move(content_types.defaults);

  // 2. _rels/.rels — locate the workbook part path.
  if (!zip.has_entry(kPackageRelsPath)) {
    return make_error(FormulonErrorCode::kIoRelationshipBroken, "_rels/.rels: missing from package", kReaderContext);
  }
  ASSIGN_OR_RETURN(auto root_rels, zip.read_entry(kPackageRelsPath));
  ASSIGN_OR_RETURN(const std::string workbook_path, ooxml::resolve_office_document_path(root_rels));
  ASSIGN_OR_RETURN(auto package_rels, ooxml::read_unknown_package_rels(root_rels, "ooxml_reader"));

  // 3. xl/_rels/workbook.xml.rels — load and validate. We need both the
  // sheet rId -> part-path map (for the per-sheet read loop below) and
  // the resolved paths for the sharedStrings / styles parts so we can
  // load them at the right point in the pipeline.
  ASSIGN_OR_RETURN(auto wb_rels_or, ooxml::load_workbook_rels(zip, workbook_path));
  ooxml::WorkbookRels& wb_rels = wb_rels_or;

  // 4. xl/workbook.xml — the <sheets> list (in document order).
  ASSIGN_OR_RETURN(
      auto wb_bytes_or,
      ReadRequiredPart(zip, ooxml::PartTarget{workbook_path}, FormulonErrorCode::kIoSheetCorrupt,
                       "workbook.xml: part not found at relationship target", kReaderContext, "workbook_path"));
  const std::vector<std::uint8_t>& wb_bytes = wb_bytes_or;

  pugi::xml_document wb_doc;
  RETURN_IF_ERROR(load_xml_part(wb_doc, wb_bytes, "ooxml_reader", "workbook.xml", kNsSpreadsheetMl));
  pugi::xml_node wb_root = wb_doc.child("workbook");
  if (!wb_root) {
    return make_error(FormulonErrorCode::kIoSheetCorrupt, "workbook.xml: missing <workbook> root",
                      "context=ooxml_reader part=" + workbook_path);
  }
  pugi::xml_node sheets_node = wb_root.child("sheets");
  if (!sheets_node) {
    return make_error(FormulonErrorCode::kIoSheetCorrupt, "workbook.xml: missing <sheets>",
                      "context=ooxml_reader part=" + workbook_path);
  }

  // Build the workbook bottom-up: empty container, then append sheets in
  // document order. `create_empty()` keeps this loop simple — no implicit
  // Sheet1 to overwrite or remove. The workbook kind is set up-front so
  // any subsequent error path (e.g. corrupt sheet) still returns metadata
  // consistent with the `[Content_Types].xml` declaration we observed.
  Workbook wb = Workbook::create_empty();
  wb.set_kind(workbook_kind);
  // The package's style table is authoritative, including when the package
  // has none: back-filling the factory's seeded defaults would invent style
  // records the file never carried and change how a dangling `s=` resolves.
  wb.set_styles(StylesTable{});

  // Capture the `<workbook>` root's extra namespace declarations (and
  // `mc:Ignorable`) so the writer can re-emit them. The raw `<bookViews>`
  // capture below can carry namespaced attributes (e.g. `xr2:uid`) whose
  // prefixes are declared only on this root; without re-declaring them the
  // re-emitted fragment is malformed XML and Excel refuses the file. The
  // same helper handles the `<worksheet>` root (see `ooxml::apply_worksheet_metadata`).
  wb.set_workbook_root_extra_attrs(capture_root_extra_ns_attrs(wb_root));

  // Track which sheet relationships were consumed, so the unknown-parts
  // computation can subtract them.
  std::unordered_set<std::string> consumed_parts;
  consumed_parts.insert("[Content_Types].xml");
  consumed_parts.insert(std::string(kPackageRelsPath));
  consumed_parts.insert(workbook_path);
  consumed_parts.insert(ooxml::rels_path_for_part(workbook_path));
  std::vector<PassthroughPart> extra_passthrough_parts;

  ASSIGN_OR_RETURN(auto sheet_part_paths, ReadSheetList(sheets_node, wb_rels, workbook_path, wb, consumed_parts));

  ooxml::apply_workbook_part_settings(wb_root, wb);

  // The workbook owns the text-storage deque; readers append directly
  // into `wb.mutable_text_storage()`. This keeps `Value::text` views
  // valid for the full workbook lifetime — including after the caller
  // moves `wb` out of the read result and discards the result. A
  // `std::deque` (pointer-stable across appends) is required so the
  // views handed to cells remain valid as later strings are appended.
  std::deque<std::string>& result_text_storage = wb.mutable_text_storage();

  ASSIGN_OR_RETURN(SharedStringTable sst, ReadWorkbookAuxParts(zip, wb_root, wb_rels, wb, consumed_parts));
  complete_loaded_styles(wb.mutable_styles(), wb, options);

  // 4d. Defined names, after the external links their `[N]` spell and before
  // any cell formula: each formula registers against the names the file
  // states, so installing them is not an edit that invalidates loaded spills.
  ASSIGN_OR_RETURN(const std::vector<LoadedNameFold> name_folds,
                   LoadDefinedNames(wb_doc, wb_rels, wb, options, diagnostics));

  // 5. Read each sheet's <sheetData> via the cell-aware sheet reader.
  // The sheet reader appends every inline-string payload directly into
  // the workbook-owned text-storage deque, a pointer-stable
  // `std::deque` whose lifetime is the workbook's. Cells therefore
  // hold `Value::text` views that remain valid for the workbook's
  // lifetime — even after the `OoxmlReadResult` is destroyed and the
  // workbook is moved out.
  //
  // We retain each sheet's `pending_sst_cells` so the SST resolution
  // pass below can rewrite the placeholder text values without rerunning
  // the sheet walk.
  //
  // The same loop also walks each sheet's `_rels/sheetN.xml.rels` (when
  // present) to discover and load referenced table parts. Tables are
  // accumulated into `tables_metadata` and stashed on the workbook
  // after the loop; this is passive metadata for round-trip and does
  // not influence cell evaluation at this layer.
  std::vector<SheetReadContext> sheet_contexts(sheet_part_paths.size());
  std::vector<TableMetadata> tables_metadata;
  std::vector<PendingPivotTable> pending_pivots;
  for (std::size_t i = 0; i < sheet_part_paths.size(); ++i) {
    const ooxml::PartTarget& sheet_part = sheet_part_paths[i];
    sheet_contexts[i].host = load_host(wb, options);
    if (wb.sheet(i).is_opaque_ooxml_sheet()) {
      RETURN_IF_ERROR(ReadOpaqueSheet(zip, wb, i, sheet_part, sheet_contexts[i], result_text_storage, diagnostics));
      continue;
    }
    RETURN_IF_ERROR(ReadWorksheetPart(zip, wb, i, sheet_part, sax_threshold, sheet_contexts[i], result_text_storage,
                                      diagnostics, consumed_parts, extra_passthrough_parts, tables_metadata,
                                      pending_pivots));
  }

  // 5b. Conditional-format and data-validation formulas name other books
  // through the same `[N]` cell formulas do.
  ingest_feature_formulas(wb, Workbook::FormulaSource::kEntered, load_host(wb, options));
  merge_cf_rules_on_load(wb);

  // Every sheet view and visibility is loaded: settle the active sheet as Excel does on open.
  wb.apply_open_active_sheet_rule();

  // 6. Resolve every queued SST reference: replace each cell's
  // `Text("")` placeholder with a view into the SST entry. We use
  // `Sheet::set_cell_cached_value` directly rather than
  // `Workbook::set_cell_value` because (a) these cells are pure data
  // (no formula text to disturb) and (b) the workbook is freshly built
  // from disk, so there is no live dep-graph state to dirty.
  std::uint32_t pending_sst_count = 0;
  ResolveSharedStrings(wb, sheet_contexts, sst, &pending_sst_count);

  // 6a. Restore the rich values the file saved, before the spill regions are
  // registered: a blocked anchor keeps its footprint rather than a one-cell
  // region, and a phantom's real error is captured into its region. A
  // constant saved with a spill rich value waits for the pivots (step 9). An
  // opaque value is kept on its cell.
  RichValueSet rich_values;
  std::vector<DeferredSpillAnchor> deferred_spill_anchors;
  RestoreSavedRichValues(zip, wb, sheet_contexts, rich_values, deferred_spill_anchors, consumed_parts,
                         wb_rels.unknown_rels);

  // 6b. Register each sheet's dynamic-array spill regions, now that every
  // SST reference is resolved. This must run after step 6: a spill
  // region's phantom cells capture their footprint's `cached_value` at
  // registration time, so registering before SST resolution would freeze
  // an SST-typed phantom's unresolved `Text("")` placeholder into the
  // region rather than the string it actually holds (see
  // `SheetReadContext::array_anchors`).
  for (std::size_t i = 0; i < sheet_contexts.size(); ++i) {
    if (auto r = RegisterArraySpills(wb.sheet(i), sheet_contexts[i].array_anchors); !r) {
      return std::move(r.error());
    }
  }

  // 6c. A formula is a dynamic-array formula exactly when its `cm=` names
  // the XLDAPR entry of `xl/metadata.xml`; any other (a legacy CSE block, an
  // implicit-intersection formula) keeps its legacy meaning.
  MarkLoadedDynamicArrays(zip, wb, sheet_contexts);

  // 6d. Group the formulas as Excel does on open, now that spills and dynamic-array marks are known.
  for (std::size_t i = 0; i < sheet_contexts.size(); ++i) {
    regroup_loaded_shared_formulas(wb.sheet(i));
  }

  // 8. Tables — already accumulated in the per-sheet loop above. Move
  // the workbook-scope vector onto the workbook for round-trip.
  AdoptTables(wb, tables_metadata, load_host(wb, options));

  // 9. Pivot caches. The workbook XML's `<pivotCaches>` element pairs
  // each `cacheId` with a workbook-scoped relationship id; the
  // workbook rels file resolves that id to the part path of the
  // `pivotCacheDefinition*.xml`. Each definition's own rels file (if
  // present) points at the matching `pivotCacheRecords*.xml`. We load
  // both parts here so the workbook owns a fully populated
  // `pivot::PivotCache` ready for evaluation; the pivot tables the sheet
  // loop above read are then attached, referencing these caches by id.
  std::unordered_set<std::string> unmodelled_pivot_parts;
  RETURN_IF_ERROR(ReadPivotCaches(zip, wb_root, wb_rels, workbook_path, wb, consumed_parts, pending_pivots,
                                  unmodelled_pivot_parts, diagnostics));
  AttachPivotTables(zip, wb, pending_pivots, consumed_parts, unmodelled_pivot_parts, diagnostics);

  // Both pivot tables (per sheet) and their caches (workbook-level) are
  // now in memory. Resolve each table's field / item names against its
  // bound cache so GETPIVOTDATA can match a field by its source-column
  // name (the pivot-table part links to the cache only by index). The
  // loop body lives in the pivot layer to keep this reader hook minimal.
  pivot::resolve_all_pivot_names(wb);
  // A pivot saved blocked is recognised by its anchor's rich value; one whose
  // anchor has none (an older file, or rich parts left passthrough) by its shape.
  restore_deferred_spill_anchors(wb, deferred_spill_anchors);
  wb.adopt_saved_blocked_pivots();
  // Cells and tables are both loaded, so the totals cells settle the columns' totals metadata.
  wb.normalize_table_totals_cells();
  wb.respell_loaded_formulas(load_profile(wb, options), name_folds);

  // Compute unknown_parts: every part the reader did not consume,
  // captured raw so the writer can re-emit it verbatim. Two sources:
  //   (1) `<Override>`-listed parts the reader did not model — captured
  //       with their declared content type so the writer replicates the
  //       `<Override>` registration.
  //   (2) Default-typed parts (vbaProject.bin, xl/media/*, drawings,
  //       VML, their rels, ...) declared only via `<Default Extension>`
  //       — captured with an empty content type; the writer relies on
  //       the round-tripped `<Default>` registration.
  ASSIGN_OR_RETURN(auto unknown_parts, CollectUnknownParts(zip, override_part_entries, extra_passthrough_parts,
                                                           consumed_parts, rich_values));

  // Stable order so callers / tests can compare deterministically.
  sort_passthrough_parts(unknown_parts);
  RecordOpaqueSheetStrings(wb, sst, unknown_parts);
  mark_model_derived_parts(wb, unknown_parts);
  MarkUnmodelledPivotParts(unmodelled_pivot_parts, unknown_parts);

  // The workbook is the sole owner of the passthrough payload; the read
  // result does not mirror it. Handing it over by move keeps a package
  // with an 80 MB embedded image at one resident copy rather than two.
  wb.set_passthrough_parts(std::move(unknown_parts));
  wb.set_unknown_workbook_rels(std::move(wb_rels.unknown_rels));
  wb.set_unknown_package_rels(std::move(package_rels));
  wb.set_default_content_types(std::move(default_content_types));

  // Last, once nothing else dirties formulas: the stale set Excel opens with follows `ca="1"`.
  std::vector<std::vector<CellAddress>> recalc_marked(sheet_contexts.size());
  std::vector<std::vector<CellAddress>> arrays_without_aca(sheet_contexts.size());
  for (std::size_t i = 0; i < sheet_contexts.size(); ++i) {
    recalc_marked[i] = std::move(sheet_contexts[i].recalc_marked);
    arrays_without_aca[i] = std::move(sheet_contexts[i].arrays_without_aca);
  }
  finish_loaded_workbook(wb, options, recalc_marked, arrays_without_aca);
  // An .xlsx stores no XTI table; the loaded order would be load traversal, not Excel's.
  wb.set_xti_order({});
  io::renumber_external_links_by_first_use(wb);

  OoxmlReadResult result{std::move(wb), pending_sst_count, diagnostics};
  return result;
}

Expected<OoxmlReadResult, Error> read_ooxml(ByteSpan bytes, const ReadOptions& options) {
  return ReadOoxmlWithThreshold(bytes, kSaxThresholdBytes, options);
}

namespace internal {

Expected<OoxmlReadResult, Error> ReadOoxmlWithSaxThresholdForTesting(ByteSpan bytes, std::size_t sax_threshold) {
  return ReadOoxmlWithThreshold(bytes, sax_threshold, ReadOptions{});
}

}  // namespace internal

}  // namespace io
}  // namespace formulon
