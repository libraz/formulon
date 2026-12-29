//
// Worksheet-part reads for the OOXML reader: one ordinary worksheet's cells
// (DOM or SAX by size) and non-cell metadata, the parts its own rels file
// links, and an opaque sheet's cached state. The orchestrator in
// `ooxml_reader.cpp` calls these once per sheet in workbook order.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <deque>
#include <string>
#include <string_view>
#include <unordered_set>
#include <utility>
#include <vector>

#include "io/comments_reader.h"
#include "io/ooxml/package_validator.h"
#include "io/ooxml/pivot_parts_reader.h"
#include "io/ooxml/rels_walker.h"
#include "io/ooxml/sheet_aux_rels_reader.h"
#include "io/ooxml/worksheet_metadata_reader.h"
#include "io/ooxml_defs.h"
#include "io/ooxml_reader_internal.h"
#include "io/package_diagnostics.h"
#include "io/sax_xml_reader.h"
#include "io/sheet_overlay_reader.h"
#include "io/sheet_reader.h"
#include "io/tables_reader.h"
#include "io/threaded_comments_io.h"
#include "io/xlsb/chartsheet_records.h"
#include "io/xml_utils.h"
#include "io/zip_reader.h"
#include "passthrough_part.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/status_macros.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace {

// Content type for the binary printer-settings part; this reader
// stamps it onto the passthrough record when it captures a sheet's
// printer-settings bytes (the sheet aux-rels reader only resolves the
// path; this reader owns the round-trip wrapping).
constexpr std::string_view kCtPrinterSettings =
    "application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings";

/// Loads the parts a worksheet's own rels file points at (tables, pivot tables,
/// printer settings, threaded comments, comments / VML, drawing). Table and pivot
/// resolution run before the auxiliary pass so error precedence is stable. Pivot
/// tables are queued in `pending_pivots`, to be attached once the caches are read.
Expected<void, Error> ReadSheetRelParts(ZipReader& zip, Workbook& wb, std::size_t i, const std::string& sheet_path,
                                        const pugi::xml_document& sheet_doc,
                                        std::unordered_set<std::string>& consumed_parts,
                                        std::vector<PassthroughPart>& extra_passthrough_parts,
                                        std::vector<TableMetadata>& tables_metadata,
                                        std::vector<ooxml::PendingPivotTable>& pending_pivots,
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

  RETURN_IF_ERROR(
      ooxml::QueueSheetPivotTables(zip, sheet_rels_doc, sheet_dir, sheet_head, i, pending_pivots, diagnostics));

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
  std::vector<std::string> skipped_thread_ids;
  if (ooxml::has_part(zip, aux.threaded_comments)) {
    ASSIGN_OR_RETURN(auto tb, zip.read_entry(aux.threaded_comments.path));
    ASSIGN_OR_RETURN(auto threads, read_threaded_comments(tb, &skipped_thread_ids));
    if (diagnostics != nullptr) {
      diagnostics->skipped_feature_count += static_cast<std::uint32_t>(skipped_thread_ids.size());
    }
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
    std::uint32_t skipped_notes = 0;
    ASSIGN_OR_RETURN(auto comments, read_comments(cb, &authors, &skipped_notes));
    if (diagnostics != nullptr) {
      diagnostics->skipped_feature_count += skipped_notes;
    }
    const std::uint32_t orphaned_stubs =
        drop_thread_stubs(comments, wb.sheet(i).threaded_comments(), skipped_thread_ids);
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
    wb.sheet(i).set_comment_vml_shapes(comment_shapes_read_with(wb.sheet(i), skipped_notes + orphaned_stubs));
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

}  // namespace

/// Reads an opaque sheet's cached state: a chartsheet's drawing link, or a macrosheet's cached cell values.
/// The raw part stays unconsumed so it flows into passthrough.
Expected<void, Error> ReadOpaqueSheet(ZipReader& zip, Workbook& wb, std::size_t i, const ooxml::PartTarget& sheet_part,
                                      SheetReadContext& sheet_ctx, std::deque<std::string>& result_text_storage,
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
Expected<void, Error> ReadWorksheetPart(ZipReader& zip, Workbook& wb, std::size_t i,
                                        const ooxml::PartTarget& sheet_part, std::size_t sax_threshold,
                                        SheetReadContext& sheet_ctx, std::deque<std::string>& result_text_storage,
                                        ReadDiagnostics& diagnostics, std::unordered_set<std::string>& consumed_parts,
                                        std::vector<PassthroughPart>& extra_passthrough_parts,
                                        std::vector<TableMetadata>& tables_metadata,
                                        std::vector<ooxml::PendingPivotTable>& pending_pivots) {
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

}  // namespace io
}  // namespace formulon
