//
// Relationship / Override XML emission helpers for the OOXML writer.
// Path-shaping helpers that turn package paths into the various
// relative forms OOXML expects, plus the actual `<Relationship>` /
// `<Override>` element writers. Internal to `src/io/ooxml/`; not part
// of the public API.
//
// The shared content-type and relationship-type URI constants live in
// the writer-side TUs themselves (anonymous namespace of
// `ooxml_writer.cpp`) rather than this header: keeping them with
// internal linkage avoids ODR-emit overhead in WASM for sibling TUs
// that do not actually consume the strings (e.g.
// `emission_plan.cpp`).

#ifndef FORMULON_IO_OOXML_RELATIONSHIP_WRITER_H_
#define FORMULON_IO_OOXML_RELATIONSHIP_WRITER_H_

#include <cstdint>
#include <string>
#include <string_view>
#include <unordered_set>
#include <vector>

#include "io/package_diagnostics.h"

namespace formulon {
class Workbook;
struct PassthroughPart;
namespace io {

// ---------------------------------------------------------------------------
// Path-shaping helpers
// ---------------------------------------------------------------------------

/// Builds the `Target=` value for a workbook rels file. Package parts below
/// `xl/` lose that leading segment because the rels file lives in `xl/`;
/// package-root parts step out of that directory with `../` (for example,
/// `customXml/item1.xml` becomes `../customXml/item1.xml`). The returned
/// string owns its storage so callers cannot retain a view into a temporary.
std::string TargetRelativeToWorkbook(std::string_view package_path);

/// Builds the `Target=` value for a worksheet rels file: prefixes the
/// path with `"../"` so it resolves against the `xl/worksheets/`
/// directory (e.g. `"xl/printerSettings/printerSettings1.bin"` ->
/// `"../printerSettings/printerSettings1.bin"`); package-root parts use
/// `"../../"` (e.g. `"customXml/item1.xml"` ->
/// `"../../customXml/item1.xml"`).
std::string TargetRelativeToWorksheet(std::string_view package_path);

/// The `Target=` value naming package part `to` from the rels of part `from`:
/// `../` for each directory of `from` below their common prefix, then the rest
/// of `to` (`xl/pivotTables/pivotTable1.xml` names
/// `xl/pivotCache/pivotCacheDefinition1.xml` as `../pivotCache/pivotCacheDefinition1.xml`).
std::string TargetRelativeToPart(std::string_view from, std::string_view to);

// ---------------------------------------------------------------------------
// Relationship / Override XML emitters
// ---------------------------------------------------------------------------

/// Appends the `<Relationships xmlns=...>` start tag plus its trailing newline.
void BeginRelationships(std::string& out);

/// Appends the `</Relationships>` end tag plus its trailing newline.
void EndRelationships(std::string& out);

/// Appends a single `<Override PartName="/<path>" ContentType="<ct>"/>`
/// entry plus its trailing newline. Used by the package-level Content
/// Types builder for the per-table / per-pivot / per-comments /
/// passthrough Override blocks. `path` is escaped to defend against
/// passthrough paths carrying XML-critical characters; `ct` is a
/// writer-controlled string view and is emitted verbatim unless
/// `escape_content_type` is true for a passthrough content type.
void AppendOverride(std::string& out, std::string_view path, std::string_view ct, bool escape_path = false,
                    bool escape_content_type = false);

/// Appends an `<Override>` for each kept passthrough part that carried an
/// explicit content type; parts without one are covered by the package's
/// `<Default>` entries. Path and content type are escaped, as either may carry
/// XML-critical bytes.
void AppendPassthroughOverrides(std::string& out, const std::vector<const PassthroughPart*>& parts);

/// Appends a single `<Default Extension="<extension>"
/// ContentType="<ct>"/>` entry plus its trailing newline; both values are
/// attribute-escaped.
void AppendDefault(std::string& out, std::string_view extension, std::string_view ct);

/// Appends a single `<Relationship Id="<id>" Type="<type>"
/// Target="<target>"/>` entry plus its trailing newline. `id` and `type` are
/// always attribute-escaped; `target` only with `escape_target`.
void AppendRelationship(std::string& out, std::string_view id, std::string_view type, std::string_view target,
                        bool target_external = false, bool escape_target = false);

/// Same as the string-view overload but formats `"rId<rid>"` as the
/// relationship id.
void AppendRelationship(std::string& out, std::uint32_t rid, std::string_view type, std::string_view target,
                        bool target_external = false, bool escape_target = false);

/// A whole `_rels` part holding the single relationship `rId1` of `type` to
/// `target`, as a pivot cache definition names its records and a pivot table
/// its cache definition.
std::string BuildSingleRelationshipRels(std::string_view type, std::string_view target);

/// `target` with each literal space written as `%20`, the form Excel saves an
/// external hyperlink target in. Existing escapes are left alone.
std::string EncodeTargetSpaces(std::string_view target);

/// Logs `event` for an internal relationship whose target part is not in the
/// package and notes its target in `diagnostics` (when non-null); see
/// `SettleDroppedRelationships`.
void RecordDroppedRelationship(std::string_view event, std::string_view type, std::string_view target,
                               WriteDiagnostics* diagnostics);

/// Logs `event` for a passthrough part that lost to `reason` and counts it in
/// `diagnostics` (when non-null) as dropped.
void RecordDroppedPart(std::string_view event, std::string_view path, std::string_view reason,
                       WriteDiagnostics* diagnostics);

/// Counts `path` in `diagnostics` (when non-null) as a dropped part.
void CountDroppedPart(std::string_view path, WriteDiagnostics* diagnostics);

/// The paths of every part of a pivot group the reader left unmodelled, once a
/// reference edit (`Workbook::reference_epoch()` non-zero) has made the group's
/// stored references stale; empty otherwise. Each such group whose cache
/// definition is not in `left_out` (parts the `format` save leaves out anyway)
/// is logged as `pivot.skipped` against that definition and counted once in
/// `diagnostics->deferred_feature_count` (when non-null).
std::unordered_set<std::string> StaleUnmodelledPivotParts(const Workbook& wb, std::string_view format,
                                                          const std::unordered_set<std::string>& left_out,
                                                          WriteDiagnostics* diagnostics);

/// Sets `dropped_relationship_count` to the left-out relationships whose
/// target was counted as a dropped part. Called once, after every part and
/// relationship of the save is built.
void SettleDroppedRelationships(WriteDiagnostics& diagnostics);

}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_OOXML_RELATIONSHIP_WRITER_H_
