#include "io/ooxml/slicer_cache_part.h"

#include <algorithm>
#include <cstdint>
#include <optional>

#include "io/ooxml/part_dom.h"
#include "io/xml_utils.h"
#include "pivot/pivot_cache.h"
#include "unknown_relationship.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace ooxml {

std::optional<std::uint32_t> slicer_id_of(const pivot::PivotCache& cache) {
  pugi::xml_document doc;
  if (!doc.load_string(cache.trailing_children_after_calculated_xml().c_str())) {
    return std::nullopt;
  }
  return parse_xml_u32_attr_strict(find_descendant(doc, "pivotCacheDefinition").attribute("pivotCacheId"));
}

bool is_over_pivot_cache(const pugi::xml_document& doc, std::uint32_t id) {
  return parse_xml_u32_attr_strict(find_descendant(doc, "tabular").attribute("pivotCacheId")) == id;
}

bool pivot_cache_has_slicers(const Workbook& wb, const pivot::PivotCache& cache) {
  const std::optional<std::uint32_t> id = slicer_id_of(cache);
  const auto& rels = wb.unknown_workbook_rels();
  return id.has_value() && std::any_of(rels.begin(), rels.end(), [&](const UnknownRelationship& rel) {
           pugi::xml_document doc;
           return rel.type == kSlicerCacheRelType && !rel.target_external &&
                  load_part_dom(wb, rel.target, "slicer", doc) && is_over_pivot_cache(doc, *id);
         });
}

}  // namespace ooxml
}  // namespace io
}  // namespace formulon
