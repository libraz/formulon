// The XLSB reader's per-sheet related parts: a sheet's relationships and the hyperlinks they resolve, a chartsheet
// part's state, and the drawing and notes lifted from a sheet's retained tail.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_set>
#include <utility>
#include <vector>

#include "hyperlink_address.h"
#include "io/comments_reader.h"
#include "io/ooxml/package_validator.h"
#include "io/ooxml_defs.h"
#include "io/threaded_comments_io.h"
#include "io/xlsb/chartsheet_records.h"
#include "io/xlsb/comments_records.h"
#include "io/xlsb/drawing_record.h"
#include "io/xlsb/package_loader.h"
#include "io/xlsb/reader_internal.h"
#include "io/xlsb/record_ids.h"
#include "io/xml_utils.h"
#include "io/zip_reader.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "unknown_relationship.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/status_macros.h"
#include "utils/structured_log.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace reader_detail {

using detail::ContentTypesView;
using detail::LoadSheetRelationships;

namespace {

/// Resolves the relationship ids carried by model-owned BrtHLink records.
/// Only relationships actually consumed by a hyperlink are removed from the
/// sheet's unknown relationship list; unrelated drawing/table/custom rels,
/// including unused hyperlink rels, remain available to the writer.
/// As in the xlsx reader, the first hyperlink relationship with a target
/// resolves an id, and an id none resolves leaves the link without a target.
void ResolveSheetHyperlinks(Sheet& sheet, std::vector<UnknownRelationship>& relationships) {
  std::unordered_set<std::string> consumed;
  for (Hyperlink& hyperlink : sheet.mutable_hyperlinks()) {
    if (hyperlink.rid.empty()) {
      // A present-but-empty RelID is the internal target form. Its location
      // string carries the destination and no relationship is consumed.
      continue;
    }
    const auto matched =
        std::find_if(relationships.begin(), relationships.end(), [&hyperlink](const UnknownRelationship& relationship) {
          return relationship.id == hyperlink.rid && relationship.type == kRelHyperlink && !relationship.target.empty();
        });
    if (matched == relationships.end()) {
      continue;
    }
    hyperlink.target = loaded_hyperlink_target(matched->target);
    consumed.insert(hyperlink.rid);
  }
  if (!consumed.empty()) {
    relationships.erase(std::remove_if(relationships.begin(), relationships.end(),
                                       [&consumed](const UnknownRelationship& relationship) {
                                         return relationship.type == kRelHyperlink &&
                                                consumed.count(relationship.id) != 0U;
                                       }),
                        relationships.end());
  }
}

/// Why `LiftSheetDrawing` left a sheet's drawing retained, or empty when it
/// lifted it (or the sheet has no drawing at all).
std::string_view DrawingLiftRefusal(const Sheet& sheet, const DrawingRecordScan& scan, const ContentTypesView& ct_view,
                                    const ZipReader& zip, const UnknownRelationship** lifted) {
  if (scan.count != 1U || !scan.parsed) {
    return "record_count";
  }
  if (!scan.rel_id) {
    return "payload";
  }
  std::size_t drawing_rels = 0;
  std::size_t same_id = 0;
  const UnknownRelationship* matched = nullptr;
  for (const UnknownRelationship& rel : sheet.unknown_relationships()) {
    if (rel.id == *scan.rel_id) {
      ++same_id;
    }
    if (rel.type == kRelDrawing) {
      ++drawing_rels;
      if (rel.id == *scan.rel_id) {
        matched = &rel;
      }
    }
  }
  if (same_id > 1U || drawing_rels > 1U) {
    return "rel_count";
  }
  if (matched == nullptr) {
    return "rel_missing";
  }
  if (matched->target_external) {
    return "rel_external";
  }
  if (!ooxml::is_safe_part_name(matched->target) || !zip.has_entry(matched->target)) {
    return "part_absent";
  }
  // The first Override naming the part is the one passthrough capture keeps.
  const auto it = std::find_if(ct_view.overrides.begin(), ct_view.overrides.end(),
                               [matched](const auto& entry) { return entry.first == matched->target; });
  if (it == ct_view.overrides.end() || it->second != kCtDrawing) {
    return "content_type";
  }
  *lifted = matched;
  return {};
}

}  // namespace

/// Moves a sheet's drawing from the retained tail record and its unknown
/// relationship onto `Sheet::drawing_rel_target`, which makes it editable as
/// an OOXML drawing is. A drawing that does not meet every condition stays
/// retained as before and is logged; the drawing part and everything it
/// reaches stay passthrough either way.
void LiftSheetDrawing(Sheet& sheet, std::size_t sheet_index, const ContentTypesView& ct_view, const ZipReader& zip) {
  const DrawingRecordScan scan = scan_drawing_records(sheet.xlsb_tail().after_hyperlinks);
  const bool has_drawing_rel = std::any_of(sheet.unknown_relationships().begin(), sheet.unknown_relationships().end(),
                                           [](const UnknownRelationship& rel) { return rel.type == kRelDrawing; });
  if (scan.count == 0U && !has_drawing_rel) {
    return;
  }
  const UnknownRelationship* lifted = nullptr;
  const std::string_view refusal = DrawingLiftRefusal(sheet, scan, ct_view, zip, &lifted);
  if (lifted == nullptr) {
    StructuredLog("xlsb.reader.drawing_retained")
        .field("sheet_index", static_cast<std::int64_t>(sheet_index))
        .field("reason", refusal)
        .warn();
    return;
  }
  XlsbSheetTail tail = sheet.xlsb_tail();
  strip_drawing_records(tail.after_hyperlinks);
  sheet.set_xlsb_tail(std::move(tail));
  sheet.set_drawing_rel_target(lifted->target);
  const std::string rel_id = lifted->id;
  std::vector<UnknownRelationship> rels = sheet.unknown_relationships();
  rels.erase(
      std::remove_if(rels.begin(), rels.end(), [&rel_id](const UnknownRelationship& rel) { return rel.id == rel_id; }),
      rels.end());
  sheet.set_unknown_relationships(std::move(rels));
}

/// True when every element of the VML drawing `text` is a shape, a shape type or their layout, the elements
/// `vml_non_note_shapes` reads. Text that is no XML may hold anything.
bool HoldsOnlyShapes(std::string_view text) {
  pugi::xml_document doc;
  if (!doc.load_buffer(text.data(), text.size())) {
    return false;
  }
  for (const pugi::xml_node& node : doc.document_element().children()) {
    const std::string_view name = local_name(node);
    if (node.type() == pugi::node_element && name != "shape" && name != "shapetype" && name != "shapelayout") {
      return false;
    }
  }
  return true;
}

/// Moves a sheet's notes, their VML drawing and its threads from the retained
/// BrtLegacyDrawing record and relationships into the model, as the xlsx
/// reader holds them, and so the form controls such a drawing holds on a sheet
/// without notes. The VML part stays passthrough, as it does for xlsx. A sheet
/// whose parts do not resolve one to one stays retained and is logged.
Expected<void, Error> LiftSheetNotes(Sheet& sheet, std::size_t sheet_index, const ZipReader& zip,
                                     const std::vector<FontRecord>& fonts,
                                     std::unordered_set<std::string>& consumed_parts, ReadDiagnostics& diagnostics) {
  const UnknownRelationship* comments = nullptr;
  const UnknownRelationship* vml = nullptr;
  const UnknownRelationship* threads = nullptr;
  std::size_t counts[2] = {0, 0};
  const DrawingRecordScan scan = scan_drawing_records(sheet.xlsb_tail().after_hyperlinks, kBrtLegacyDrawing);
  for (const UnknownRelationship& rel : sheet.unknown_relationships()) {
    if (rel.target_external) {
      continue;
    }
    if (rel.type == kRelComments) {
      comments = &rel;
      ++counts[0];
    } else if (rel.type == kRelThreadedComment) {
      threads = &rel;
      ++counts[1];
    } else if (rel.type == kRelVmlDrawing && scan.rel_id && rel.id == *scan.rel_id) {
      // A header or footer picture has a VML drawing of its own, named by another record.
      vml = &rel;
    }
  }
  const bool has_notes = comments != nullptr || threads != nullptr;
  if (!has_notes && scan.count == 0U) {
    return {};
  }
  if (vml == nullptr || !zip.has_entry(vml->target) ||
      (has_notes && (counts[0] != 1U || counts[1] > 1U || !zip.has_entry(comments->target) ||
                     (threads != nullptr && !zip.has_entry(threads->target))))) {
    StructuredLog("xlsb.reader.notes_retained").field("sheet_index", static_cast<std::int64_t>(sheet_index)).warn();
    return {};
  }
  ASSIGN_OR_RETURN(auto vml_bytes, zip.read_entry(vml->target));
  const std::string_view vml_text(reinterpret_cast<const char*>(vml_bytes.data()), vml_bytes.size());
  std::string other_shapes = vml_non_note_shapes(vml_text);
  if (!has_notes && other_shapes.empty() && !HoldsOnlyShapes(vml_text)) {
    StructuredLog("xlsb.reader.notes_retained").field("sheet_index", static_cast<std::int64_t>(sheet_index)).warn();
    return {};
  }
  sheet.set_comment_vml_extra_xml(std::move(other_shapes));
  sheet.set_comment_vml_path(vml->target);
  std::vector<std::string> skipped_thread_ids;
  if (threads != nullptr) {
    ASSIGN_OR_RETURN(auto thread_bytes, zip.read_entry(threads->target));
    ASSIGN_OR_RETURN(sheet.mutable_threaded_comments(), read_threaded_comments(thread_bytes, &skipped_thread_ids));
    diagnostics.skipped_feature_count += static_cast<std::uint32_t>(skipped_thread_ids.size());
    consumed_parts.insert(threads->target);
  }
  if (comments != nullptr) {
    ASSIGN_OR_RETURN(auto comment_bytes, zip.read_entry(comments->target));
    std::vector<std::string> authors;
    std::uint32_t skipped_notes = 0;
    ASSIGN_OR_RETURN(auto notes, read_comments_bin(ByteSpan{comment_bytes.data(), comment_bytes.size()}, fonts,
                                                   &authors, &skipped_notes));
    diagnostics.skipped_feature_count += skipped_notes;
    const std::uint32_t orphaned_stubs = drop_thread_stubs(notes, sheet.threaded_comments(), skipped_thread_ids);
    apply_vml_note_shapes(vml_text, notes);
    sheet.mutable_comments() = std::move(notes);
    authors.erase(
        std::remove_if(authors.begin(), authors.end(), [](const std::string& a) { return is_thread_stub_author(a); }),
        authors.end());
    sheet.set_comment_authors(std::move(authors));
    sheet.set_comment_vml_shapes(comment_shapes_read_with(sheet, skipped_notes + orphaned_stubs));
    consumed_parts.insert(comments->target);
  }

  XlsbSheetTail tail = sheet.xlsb_tail();
  strip_drawing_records(tail.after_hyperlinks, kBrtLegacyDrawing);
  sheet.set_xlsb_tail(std::move(tail));
  const std::string ids[3] = {vml->id, comments != nullptr ? comments->id : std::string(),
                              threads != nullptr ? threads->id : std::string()};
  std::vector<UnknownRelationship> rels = sheet.unknown_relationships();
  rels.erase(std::remove_if(rels.begin(), rels.end(),
                            [&ids](const UnknownRelationship& rel) {
                              return rel.id == ids[0] || (!ids[1].empty() && rel.id == ids[1]) ||
                                     (!ids[2].empty() && rel.id == ids[2]);
                            }),
             rels.end());
  sheet.set_unknown_relationships(std::move(rels));
  return {};
}

/// Applies a chartsheet part's drawing, tab colour and protection to its sheet.
Expected<void, Error> LoadChartsheetPart(const ZipReader& zip, const std::string& sheet_path, Sheet& sheet) {
  ASSIGN_OR_RETURN(const auto chartsheet_bytes, zip.read_entry(sheet_path));
  if (const Expected<ChartsheetXml, Error> chartsheet =
          chartsheet_xml_from_records(ByteSpan{chartsheet_bytes.data(), chartsheet_bytes.size()})) {
    apply_chartsheet_part(chartsheet.value().xml, sheet);
  }
  // The colour stands even when the record's other state keeps it out of the converted `<sheetPr>`.
  if (const std::optional<ColorSpec> tab_color =
          chartsheet_tab_color_from_records(ByteSpan{chartsheet_bytes.data(), chartsheet_bytes.size()})) {
    sheet.mutable_print_settings().tab_color = *tab_color;
  }
  sheet.set_chartsheet_protection(
      chartsheet_protection_from_records(ByteSpan{chartsheet_bytes.data(), chartsheet_bytes.size()}));
  return {};
}

/// Loads a sheet's relationships, resolves its hyperlinks and keeps the relationships on the sheet.
Expected<void, Error> LoadSheetRels(const ZipReader& zip, const std::string& sheet_path, Sheet& sheet,
                                    std::unordered_set<std::string>& consumed_parts) {
  // The sheet's own rels file resolves the relationship ids carried by the
  // retained tail records (hyperlink targets, drawing and table parts). It
  // is `rels`-Default-typed, so the Override-driven passthrough loop below
  // never sees it; keeping every entry — none of them are modelled by the
  // binary reader — preserves both the ids and their targets.
  const std::string sheet_rels_path = ooxml::rels_path_for_part(sheet_path);
  if (zip.has_entry(sheet_rels_path)) {
    ASSIGN_OR_RETURN(auto rels_or, LoadSheetRelationships(zip, sheet_rels_path, ooxml::dir_of(sheet_path)));
    auto relationships = std::move(rels_or);
    ResolveSheetHyperlinks(sheet, relationships);
    sheet.set_unknown_relationships(std::move(relationships));
    consumed_parts.insert(sheet_rels_path);
  }
  return {};
}

}  // namespace reader_detail
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
