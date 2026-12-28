//
// Implementation of `io/ooxml/rels_walker.h`.

#include "io/ooxml/rels_walker.h"

#include <utility>

namespace formulon {
namespace io {
namespace ooxml {

Expected<void, Error> visit_relationship_nodes(const pugi::xml_document& doc, RelationshipVisit visit, void* ctx) {
  const pugi::xml_node root = relationship_root(doc);
  const bool legacy_root = is_legacy_relationships_root(root);
  for (const pugi::xml_node rel : root.children()) {
    if (!is_relationship_element(rel, legacy_root)) {
      continue;
    }
    auto status = visit(ctx, rel);
    if (!status) {
      return std::move(status.error());
    }
  }
  return Expected<void, Error>::Ok();
}

Expected<void, Error> visit_relationship_nodes(const ZipReader& zip, std::string_view rels_path, std::string_view label,
                                               std::string_view context, RelationshipVisit visit, void* ctx) {
  pugi::xml_document doc;
  RETURN_IF_ERROR(load_relationship_document(zip, rels_path, label, context, &doc));
  return visit_relationship_nodes(doc, visit, ctx);
}

}  // namespace ooxml
}  // namespace io
}  // namespace formulon
