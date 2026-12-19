
#include "io/ooxml/sheet_aux_rels_reader.h"

#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "io/ooxml/package_validator.h"
#include "io/ooxml/rels_walker.h"
#include "io/ooxml_defs.h"
#include "pugixml.hpp"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/status_macros.h"

namespace formulon {
namespace io {
namespace ooxml {

Expected<std::vector<std::string>, Error> collect_sheet_table_targets(const pugi::xml_document& document,
                                                                      std::string_view sheet_dir) {
  return collect_relationship_targets(document, sheet_dir, kRelTable);
}

Expected<SheetAuxRels, Error> collect_sheet_aux_rels(const pugi::xml_document& document, std::string_view sheet_dir,
                                                     std::string_view legacy_drawing_body_rid) {
  SheetAuxRels out;
  // A sheet may declare up to two `kRelVmlDrawing` relationships (comment
  // geometry and header/footer image); collect every candidate here and
  // resolve which one is the modelled comment-VML slot after the walk,
  // once `out.comments_path` and every candidate id/target is known.
  struct VmlCandidate {
    std::string id;
    std::string path;
  };
  std::vector<VmlCandidate> vml_candidates;
  RETURN_IF_ERROR(visit_relationship_nodes(document, [&](const pugi::xml_node& rel) -> Expected<void, Error> {
    const std::string_view type = rel.attribute("Type").value();
    const std::string_view target = rel.attribute("Target").value();
    if (target.empty()) {
      return Expected<void, Error>::Ok();
    }
    if (type == kRelHyperlink) {
      const std::string id = rel.attribute("Id").value();
      if (id.empty()) {
        return Expected<void, Error>::Ok();
      }
      // Hyperlink targets are external URLs — preserve them exactly as
      // the OOXML producer wrote them (no relative-path resolution).
      out.hyperlink_rid_to_target.emplace(id, std::string(target));
    } else if (type == kRelComments) {
      ASSIGN_OR_RETURN(auto resolved, resolve_relative_path(sheet_dir, target));
      out.comments_path = std::move(resolved);
    } else if (type == kRelThreadedComment) {
      ASSIGN_OR_RETURN(auto resolved, resolve_relative_path(sheet_dir, target));
      out.threaded_comments_path = std::move(resolved);
    } else if (type == kRelVmlDrawing) {
      ASSIGN_OR_RETURN(auto resolved, resolve_relative_path(sheet_dir, target));
      vml_candidates.push_back(VmlCandidate{std::string(rel.attribute("Id").value()), std::move(resolved)});
    } else if (type == kRelPrinterSettings) {
      ASSIGN_OR_RETURN(auto resolved, resolve_relative_path(sheet_dir, target));
      out.printer_settings_rid.assign(rel.attribute("Id").value());
      out.printer_settings_path = std::move(resolved);
    } else if (type == kRelDrawing) {
      ASSIGN_OR_RETURN(auto resolved, resolve_relative_path(sheet_dir, target));
      out.drawing_path = std::move(resolved);
    } else if (type != kRelTable && type != kRelPivotTable) {
      ASSIGN_OR_RETURN(auto entry, make_unknown_relationship(rel, sheet_dir));
      if (!entry.id.empty()) {
        out.unknown_rels.push_back(std::move(entry));
      }
    }
    return Expected<void, Error>::Ok();
  }));
  // Select the one `kRelVmlDrawing` candidate that models comment
  // geometry: prefer the id the worksheet body's `<legacyDrawing>`
  // element names, since that is the unambiguous signal a producer
  // gives us. When nothing matches (no `<legacyDrawing>` element, or its
  // id names no relationship in this file) but the sheet does have
  // comments, fall back to the first candidate in document order so a
  // single-VML sheet still round-trips its comment geometry. Every
  // other candidate is preserved verbatim in `unknown_rels` instead of
  // being silently dropped.
  std::size_t selected = vml_candidates.size();
  if (!legacy_drawing_body_rid.empty()) {
    for (std::size_t i = 0; i < vml_candidates.size(); ++i) {
      if (vml_candidates[i].id == legacy_drawing_body_rid) {
        selected = i;
        break;
      }
    }
  }
  if (selected == vml_candidates.size() && !out.comments_path.empty() && !vml_candidates.empty()) {
    selected = 0;
  }
  for (std::size_t i = 0; i < vml_candidates.size(); ++i) {
    if (i == selected) {
      out.vml_path = vml_candidates[i].path;
      continue;
    }
    if (vml_candidates[i].id.empty()) {
      continue;
    }
    UnknownRelationship entry;
    entry.id = vml_candidates[i].id;
    entry.type = std::string(kRelVmlDrawing);
    entry.target = vml_candidates[i].path;
    entry.target_external = false;
    out.unknown_rels.push_back(std::move(entry));
  }
  return out;
}

Expected<std::vector<UnknownRelationship>, Error> collect_sheet_pivot_table_rels(const pugi::xml_document& document,
                                                                                 std::string_view sheet_dir) {
  std::vector<UnknownRelationship> out;
  RETURN_IF_ERROR(visit_relationship_nodes(document, [&](const pugi::xml_node& rel) -> Expected<void, Error> {
    if (std::string_view(rel.attribute("Type").value()) == kRelPivotTable &&
        !std::string_view(rel.attribute("Target").value()).empty()) {
      ASSIGN_OR_RETURN(auto entry, make_unknown_relationship(rel, sheet_dir));
      out.push_back(std::move(entry));
    }
    return Expected<void, Error>::Ok();
  }));
  return out;
}

}  // namespace ooxml
}  // namespace io
}  // namespace formulon
