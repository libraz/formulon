//
// Per-package emission plan for the OOXML writer. Centralises the
// numbering and collision-detection logic the writer used to derive
// across multiple passes. Built once at the top of `write_ooxml()`;
// consumed by every subsequent part builder so the file naming stays
// consistent across `[Content_Types].xml`, workbook rels, sheet rels,
// and the per-part `AddPart` calls themselves. Internal to
// `src/io/ooxml/`; not part of the public API.

#ifndef FORMULON_IO_OOXML_EMISSION_PLAN_H_
#define FORMULON_IO_OOXML_EMISSION_PLAN_H_

#include <cstddef>
#include <cstdint>
#include <memory>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_set>
#include <vector>

#include "cell.h"
#include "io/ooxml/external_link_writer.h"
#include "io/ooxml/part_number_allocator.h"
#include "io/package_diagnostics.h"
#include "io/rich_value_errors.h"
#include "io/rich_values.h"
#include "io/xlsb/user_book_views.h"
#include "passthrough_part.h"
#include "row_cells.h"
#include "workbook.h"

namespace formulon {

struct PassthroughPart;
struct TableMetadata;
struct ExternalLinkRecord;

namespace pivot {
class PivotCache;
class PivotTable;
}  // namespace pivot

namespace io {

/// Result of building a single per-sheet `_rels` file: the serialised
/// XML alongside the rId strings the writer assigned to each
/// rId-bearing feature in document order. The orchestrator threads
/// these back into the worksheet body so its `r:id` references always
/// name a relationship that actually exists in this same result's
/// `xml`. Defined here (rather than alongside `BuildSheetRels` in
/// `sheet_xml_builder.h`) so `EmissionPlan` can hold one precomputed
/// instance per sheet and every consumer reads that single build
/// instead of re-deriving it.
struct SheetRelsResult {
  std::string xml;
  // Number of `<Relationship>` elements actually written into `xml`.
  // An empty rels file is invalid OOXML (Excel repairs it away), so
  // callers gate the `_rels/sheetN.xml.rels` part on this being > 0
  // instead of re-deriving their own "does this sheet have rels"
  // predicate from the sheet's feature flags.
  std::size_t relationship_count = 0;
  // rId assigned to each entry of the sheet's `sheet_tables` list, in
  // the same order, so `<tablePart r:id>` always names the id this
  // rels file actually declared for that table -- independent of
  // whatever other relationship types occupy lower-numbered ids.
  std::vector<std::string> table_rids;
  std::vector<std::string> hyperlink_rids;
  std::string printer_settings_rid;
  // rId minted for the sheet's DrawingML relationship, or empty when the
  // sheet anchors no drawing. Threaded back into the worksheet body so
  // its `<drawing r:id>` element matches the rels entry.
  std::string drawing_rid;
  // rId minted for the comments' legacy VML drawing, or empty when the
  // sheet has no comments.
  std::string legacy_drawing_rid;
};

/// Path membership index over a caller-owned list of passthrough pointers.
///
/// The index owns only sorted positions, never the parts themselves. The
/// source list is part of the emission plan's immutable input, so the index
/// records its data pointer and size and uses a binary search while both match.
/// A hand-built plan, a list that was appended to after indexing, or an index
/// that was never prepared falls back to the old null-safe linear lookup.
/// In-place, same-size mutation cannot be detected here; callers keep the
/// list and its pointed-to parts immutable while emitting a plan.
struct PassthroughPathIndex {
  /// Builds the path order over `parts`. Equal paths retain source order and
  /// null entries sort after every non-null part.
  void reset(const std::vector<const PassthroughPart*>& parts);

  /// Returns the first source-order part whose path equals `path`, or null.
  const PassthroughPart* find(const std::vector<const PassthroughPart*>& parts, std::string_view path) const;

  /// True when `find` locates a part.
  bool contains(const std::vector<const PassthroughPart*>& parts, std::string_view path) const;

 private:
  std::vector<std::uint32_t> order_;
  const PassthroughPart* const* source_data_ = nullptr;
  std::size_t source_size_ = 0;
  bool prepared_ = false;
};

/// Plan we build up before any miniz call: which sheets own which
/// table parts, what filename each table uses, what passthrough parts
/// we'll emit. Centralising this here keeps `BuildContentTypes` /
/// `AddPart` calls trivial and avoids re-deriving table numbering from
/// two places.
struct EmissionPlan {
  // True when the writer generated xl/sharedStrings.xml from literal text
  // cells. This also reserves the path from passthrough collision handling.
  bool generated_shared_strings = false;
  // True when the writer generates xl/metadata.xml because no retained part
  // carries it: `converted_metadata` when set, else the XLDAPR entry a
  // dynamic-array formula's `cm=` names when `metadata_dynamic_arrays`, and
  // the XLRICHVALUE blocks `rich_errors` needs.
  bool generated_metadata = false;
  bool metadata_dynamic_arrays = false;
  // A verbatim `xl/metadata.bin` converted to XML; the binary part it replaces is superseded, not lost.
  std::optional<std::vector<std::uint8_t>> converted_metadata;
  // The rich values the save writes, errors and opaque ones, with the
  // `xl/richData/` parts; empty when the book keeps its rich-value parts
  // verbatim or has none.
  RichErrorTable rich_errors;
  // The regenerated `richValueRel` part and its rels, listed in
  // `passthrough_kept` in place of the read ones. `passthrough_kept` points
  // into this vector, so the plan is moved, never copied.
  std::vector<PassthroughPart> rich_value_rel_parts;
  // Drawing parts written without the adjust guides their presets do not define
  // (`drawing_guides::without_undefined_guides`), listed in `passthrough_kept`
  // in place of the read ones; reserved before it is filled, so its entries
  // never move.
  std::vector<PassthroughPart> repaired_drawing_parts;
  // True when the writer generates `kPersonsPartPath` from `Workbook::persons()`.
  bool generated_persons = false;
  // The canonical folder of `Workbook::location()`, or empty without one;
  // local hyperlink targets are written relative to it (`saved_hyperlink`).
  std::string book_directory;
  // A stale formula is left, the reason `<calcPr calcCompleted="0">` is
  // written (`Workbook::saves_stale_formulas`).
  bool stale_formulas = false;
  // Per sheet, the formula cells written `ca="1"` beyond what their formula
  // says: circular-reference members and readers, the stale ones and the
  // volatile chains (`Workbook::saved_recalc_marks`).
  std::vector<Workbook::SavedRecalcMarks> recalc_marks;
  // Custom views an `.xlsb` source kept as records, decoded for this save.
  xlsb::RecordCustomViewPlan custom_views;
  // For each sheet (by 0-based index), the in-source TableMetadata
  // entries that target it, paired with the package-relative path the
  // writer assigned (`xl/tables/tableN.xml`). `(table_ref, path)` is
  // append-only and 1:1 with `<tablePart>` rels.
  struct PerSheetTable {
    const TableMetadata* table = nullptr;
    std::string path;
    std::uint32_t numeric_id = 0;  // the table's id; the path's number unless a kept part holds that path
  };
  std::vector<std::vector<PerSheetTable>> tables_by_sheet;
  // Workbook-level pivot caches. One entry per cache a pivot table draws
  // from, in `wb.pivot_caches()` order. `numeric_id` drives the package paths; `cache_id`
  // is the workbook-level identifier consumers see (PivotTable refers
  // to it via `pivot_cache_id()`); `workbook_rid` is the rId integer
  // the workbook-rels file assigns to this cache definition.
  struct PivotCachePlan {
    const pivot::PivotCache* cache = nullptr;
    std::uint32_t numeric_id = 0;      // 1-based, package-wide
    std::string definition_path;       // "xl/pivotCache/pivotCacheDefinition1.xml"
    std::string records_path;          // "xl/pivotCache/pivotCacheRecords1.xml"; empty when saveData=0
    bool rich_records = false;         // records_path is "xl/pivotCache/richPivotRecords1.xml"
    std::string definition_rels_path;  // "xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels"; empty when saveData=0
    std::uint32_t workbook_rid = 0;    // workbook-rels rId number for this cache definition
    std::uint32_t cache_id = 0;        // PivotCache::cache_id(); used by <pivotCaches> entry
    bool slicers_only = false;         // no pivot table draws from it; listed in the workbook extension list
  };
  std::vector<PivotCachePlan> pivot_caches;
  // Pivot tables grouped by owning sheet. Each `numeric_id` is a
  // package-wide 1-based counter (independent of cache numbering); the
  // path is `xl/pivotTables/pivotTable<N>.xml`.
  //
  // ECMA-376 §12.3.19 requires each pivot-table part to declare an
  // explicit relationship to the cache definition it draws from, so the
  // plan also carries that part's own rels path and the package-relative
  // target of the matching `pivotCacheDefinition<N>.xml`. The target is
  // empty when the table's `pivot_cache_id()` matches no planned cache;
  // the writer then skips the rels part rather than emitting a dangling
  // relationship.
  struct PivotTablePlan {
    const pivot::PivotTable* table = nullptr;
    std::uint32_t numeric_id = 0;         // 1-based, package-wide
    std::string path;                     // "xl/pivotTables/pivotTable1.xml"
    std::string rels_path;                // "xl/pivotTables/_rels/pivotTable1.xml.rels"
    std::string cache_definition_target;  // "../pivotCache/pivotCacheDefinition1.xml"
  };
  std::vector<std::vector<PivotTablePlan>> pivot_tables_by_sheet;
  // Per-sheet comments / VML payload. `numeric_id` matches the
  // `comments<N>.xml` filename (1-based, package-wide). `vml_path` is
  // the per-sheet VML drawing path: the source bytes are re-emitted
  // verbatim while the sheet's comment anchors match the ones they were
  // read with, and the drawing is regenerated from the model otherwise.
  struct CommentsPlan {
    std::uint32_t numeric_id = 0;
    std::string comments_path;                    // "xl/comments<N>.xml", or empty for a VML of controls alone
    std::string vml_path;                         // "xl/drawings/vmlDrawing<N>.vml"
    std::string threaded_path;                    // "xl/threadedComments/threadedComment<N>.xml", or empty
    const PassthroughPart* vml_source = nullptr;  // non-null => use bytes verbatim
  };
  // One entry per sheet; engaged only for sheets with at least one
  // note or thread, or a comment VML holding form controls. Disengaged
  // entries have `numeric_id == 0`.
  std::vector<CommentsPlan> comments_by_sheet;
  // External link relationships. One entry per `wb.external_links()` in
  // `ExternalLinkRecord::index` order. `workbook_rid` is the writer-assigned
  // rId integer for the workbook.xml.rels Relationship and the matching
  // `<externalReference r:id>` attribute in workbook.xml. A loaded body the
  // model still matches rides through `passthrough_parts()`; any other
  // link's body is `generated_body`, written at `part_path` (the record's
  // own path, or the smallest unused `externalLink<k>.xml`). `written` is
  // false only for an OLE / DDE link whose body never arrived. The per-link
  // rels file is always generated.
  struct ExternalLinkPlan {
    const ExternalLinkRecord* record = nullptr;
    std::uint32_t workbook_rid = 0;
    std::string part_path;
    std::string generated_body;
    bool written = false;
  };
  std::vector<ExternalLinkPlan> external_links;
  // `[N]` numbering over the written links, for the storage formatter.
  ExternalLinkOrdinals external_link_ordinals;
  // Passthrough parts we will keep. Entries that collide with a
  // generated path are dropped here (with a warning) so downstream
  // emission can blindly write everything in the list.
  std::vector<const PassthroughPart*> passthrough_kept;
  // One membership index shared by all relationship and part builders. It
  // points into `passthrough_kept`; the vector and pointed-to parts stay
  // immutable after this plan is built.
  PassthroughPathIndex passthrough_path_index;
  // Per sheet, the part the save writes it at: its worksheet part, a converted chartsheet's part, or a kept opaque
  // sheet's own path (`ClaimPartPath`).
  std::vector<std::string> sheet_paths;
  // Per-sheet rels build, indexed by sheet index (opaque sheets carry a
  // default-constructed, unused entry). Built once after passthrough
  // collision filtering so internal unknown relationships only survive when
  // their payload remains available in `passthrough_kept`.
  std::vector<SheetRelsResult> sheet_rels;
};

/// Package path of the generated person list.
inline constexpr std::string_view kPersonsPartPath = "xl/persons/person.xml";

/// Fixed package paths of the generated workbook-level parts.
inline constexpr std::string_view kWorkbookPartPath = "xl/workbook.xml";
inline constexpr std::string_view kStylesPartPath = "xl/styles.xml";
inline constexpr std::string_view kSharedStringsPartPath = "xl/sharedStrings.xml";
inline constexpr std::string_view kMetadataPartPath = "xl/metadata.xml";

/// Holds in `numbers` every part a save may write verbatim: each passthrough part the reader kept without modelling,
/// other than a relationships part or one in `left_out`, the parts the save leaves out by kind.
void HoldVerbatimParts(const Workbook& wb, const std::unordered_set<std::string>& left_out,
                       PartNumberAllocator& numbers);

/// Claims `path` in `numbers`, with its rels when `with_rels` (a part whose rels the writer writes itself). When a
/// held part or an earlier claim has one of them, the name's trailing number (or none) moves to the next free one:
/// `xl/worksheets/sheet2.xml` becomes `sheet3.xml`.
std::string ClaimPartPath(PartNumberAllocator& numbers, const std::string& path, bool with_rels);

// The passthrough keep steps both encodings' plans share, each called in that plan's own order. `event` names the
// writer in the drop log.

/// True when a generated part takes `part`'s folded name; an unmodelled `part` is recorded as dropped.
bool SupersededByGenerated(const PassthroughPart& part, const std::unordered_set<std::string>& generated,
                           std::string_view event, WriteDiagnostics* diagnostics);

/// Takes `part`'s folded name in `kept_names`; false, with the drop recorded, when a kept part already has it.
bool ClaimPassthroughName(const PassthroughPart& part, std::unordered_set<std::string>& kept_names,
                          std::string_view event, WriteDiagnostics* diagnostics);

/// Lists `part` in `kept`, as a copy in `repaired` when it is a drawing naming undefined guides; `repaired` must not
/// reallocate, since `kept` points into it.
void KeepPassthroughPart(const PassthroughPart& part, std::string_view content_type,
                         std::vector<PassthroughPart>& repaired, std::vector<const PassthroughPart*>& kept,
                         WriteDiagnostics* diagnostics);

/// Whether an .xlsx save writes `sheet`, a chartsheet read from an .xlsb, as the `<chartsheet>` its records state.
bool IsConvertedChartsheet(const Sheet& sheet);

/// Whether an .xlsx save keeps an opaque sheet as its own part (verbatim, or a
/// converted chartsheet). An .xlsb macro or dialog sheet is written as a
/// worksheet of its stored values instead, as the .xlsb save does for an .xlsx one.
bool IsKeptOpaqueSheet(const Sheet& sheet);

/// Workbook-rels layout: sheets take rId1..rId(N), styles rId(N+1), the
/// generated shared strings (when present) the next id, and the pivot caches,
/// external links and retained relationships follow in that order.
inline std::uint32_t SheetRelId(std::size_t index) {
  return static_cast<std::uint32_t>(index + 1U);
}
inline std::uint32_t StylesRelId(std::size_t sheet_count) {
  return static_cast<std::uint32_t>(sheet_count + 1U);
}
inline std::uint32_t SharedStringsRelId(std::size_t sheet_count) {
  return static_cast<std::uint32_t>(sheet_count + 2U);
}
inline std::uint32_t FirstOptionalRelId(std::size_t sheet_count, bool generated_shared_strings) {
  return static_cast<std::uint32_t>(sheet_count + 2U + (generated_shared_strings ? 1U : 0U));
}

/// Builds the emission plan. Performs collision detection between
/// generated and passthrough paths; collisions are logged via
/// `StructuredLog` (warn) and the passthrough copy is dropped.
///
/// Every drop or fallback the plan decides on also bumps the matching
/// `diagnostics` counter. The structured log is off by default in shipped
/// builds, so those counters are the only way a caller learns that saving
/// cost it something. `diagnostics` may be NULL, which discards the
/// counts and changes nothing else — the same rule the readers follow.
/// `metadata` is what the save does with a verbatim metadata part (`convert_verbatim_metadata`).
EmissionPlan BuildEmissionPlan(const Workbook& wb, bool generated_shared_strings, WriteDiagnostics* diagnostics,
                               VerbatimMetadataConversion metadata = {});

/// Plans each sheet's comments part, VML drawing and threaded-comment part, as the xlsx and xlsb writers both name
/// them; `comments_extension` is the comments part's (".xml" or ".bin"). The three share one number, claimed in
/// `numbers`. `source_passthrough_index` is built over `source_passthrough` whenever a sheet carries a comment VML
/// path.
std::vector<EmissionPlan::CommentsPlan> plan_comment_parts(
    const Workbook& wb, const std::vector<const PassthroughPart*>& source_passthrough,
    const PassthroughPathIndex& source_passthrough_index, std::string_view comments_extension,
    PartNumberAllocator& numbers);

/// Helper: composes a path of the form `<prefix><id><suffix>` (e.g.
/// `("xl/tables/table", 3, ".xml")` -> `"xl/tables/table3.xml"`).
std::string NumberedPartPath(std::string_view prefix, std::uint32_t id, std::string_view suffix);

/// True when `plan.passthrough_kept` contains a part with the given
/// package path. Used by part builders to decide whether to emit a
/// workbook-rels relationship for a passthrough payload (theme,
/// calcChain, sharedStrings, ...).
bool HasPassthroughPart(const EmissionPlan& plan, std::string_view path);

/// True when `content_type` names a part whose body is a stream of
/// MS-XLSB binary records rather than XML.
///
/// Every such type sits under the `application/vnd.ms-excel.` vendor
/// space and, unlike its XML-bodied siblings there (the `.xlsm` /
/// `.xltm` main workbook types, `controlProperties`, the slicer parts,
/// ...), carries no `+xml` suffix. `+xml` is the discriminator OPC
/// itself defines for "this body is XML", so it is what the decision
/// keys on instead of an enumeration of part names.
///
/// The OOXML emission pipeline is the only correct place to apply this.
/// A workbook loaded from `.xlsb` must keep these parts on
/// `passthrough_parts()`, and its `<Default>` registry must keep the
/// matching extension entry, because `write_xlsb` fails with
/// `kIoContentTypeInvalid` for a Default-typed passthrough part whose
/// extension has no Default registration. Dropping either at read time
/// therefore turns a working `.xlsb` save into an error; dropping them
/// here affects only the OOXML package, whose generated parts already
/// carry the same content as XML.
///
/// Both surfaces that can leak an XLSB declaration into an OOXML
/// package — the passthrough-part filter in `BuildEmissionPlan` and the
/// `<Default>` loop in `BuildContentTypes` — share this one predicate.
bool IsXlsbBinaryContentType(std::string_view content_type);

}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_OOXML_EMISSION_PLAN_H_
