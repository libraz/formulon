//
// Shared loader and walker for OOXML `.rels` files. It validates the common
// `<Relationships><Relationship .../></Relationships>` envelope and lets
// consumers revisit one parsed document without extracting it again.
//
// Internal helper for the OOXML reader. Not exposed beyond `src/io/`.

#ifndef FORMULON_IO_OOXML_RELS_WALKER_H_
#define FORMULON_IO_OOXML_RELS_WALKER_H_

#include <cstdint>
#include <string>
#include <string_view>
#include <type_traits>
#include <utility>
#include <vector>

#include "io/ooxml/package_validator.h"
#include "io/ooxml/relationship_xml.h"
#include "io/xml_utils.h"
#include "io/zip_reader.h"
#include "pugixml.hpp"
#include "unknown_relationship.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/status_macros.h"

namespace formulon {
namespace io {
namespace ooxml {

/// Reads and validates one relationship document into `out`. `label` and
/// `context` retain the diagnostics used by the ZIP-backed visitor below.
inline Expected<void, Error> load_relationship_document(const ZipReader& zip, std::string_view rels_path,
                                                        std::string_view label, std::string_view context,
                                                        pugi::xml_document* out) {
  ASSIGN_OR_RETURN(auto rels_bytes_or, zip.read_entry(rels_path));
  const std::vector<std::uint8_t>& rels_bytes = rels_bytes_or;

  pugi::xml_document& doc = *out;
  pugi::xml_parse_result parse =
      doc.load_buffer(rels_bytes.data(), rels_bytes.size(), pugi::parse_default, pugi::encoding_utf8);
  if (!parse) {
    std::string ctx("context=");
    ctx.append(context);
    ctx.append(" part=");
    ctx.append(rels_path);
    ctx.append(" desc=");
    ctx.append(parse.description());
    std::string message(label);
    message.append(": pugixml parse failed");
    return make_error(xml_parse_error_code(parse), std::move(message), std::move(ctx));
  }
  pugi::xml_node root = relationship_root(doc);
  if (!root) {
    std::string ctx("context=");
    ctx.append(context);
    ctx.append(" part=");
    ctx.append(rels_path);
    std::string message(label);
    message.append(": missing <Relationships>");
    return make_error(FormulonErrorCode::kIoRelationshipBroken, std::move(message), std::move(ctx));
  }
  return Expected<void, Error>::Ok();
}

/// The callback of `visit_relationship_nodes`; `ctx` is the pointer passed to the walk.
using RelationshipVisit = Expected<void, Error> (*)(void* ctx, const pugi::xml_node& rel);

/// Visits validated `<Relationship>` children in document order. The
/// document is validated by `load_relationship_document` before it reaches
/// this overload; a callback error short-circuits the walk.
Expected<void, Error> visit_relationship_nodes(const pugi::xml_document& doc, RelationshipVisit visit, void* ctx);

/// Loads and validates `rels_path`, then visits its relationship children;
/// a failed status short-circuits the walk.
Expected<void, Error> visit_relationship_nodes(const ZipReader& zip, std::string_view rels_path, std::string_view label,
                                               std::string_view context, RelationshipVisit visit, void* ctx);

/// The `RelationshipVisit` that calls the callable of type `Fn` at `ctx`.
template <typename Fn>
Expected<void, Error> CallRelationshipVisit(void* ctx, const pugi::xml_node& rel) {
  return (*static_cast<Fn*>(ctx))(rel);
}

/// The document walk above for a callable `fn(rel)`.
template <typename Fn>
Expected<void, Error> visit_relationship_nodes(const pugi::xml_document& doc, Fn&& fn) {
  return visit_relationship_nodes(doc, &CallRelationshipVisit<std::remove_reference_t<Fn>>,
                                  const_cast<void*>(static_cast<const void*>(&fn)));
}

/// The package walk above for a callable `fn(rel)`. The callback's return type
/// must be `Expected<void, Error>` (or implicitly convertible).
template <typename Fn>
Expected<void, Error> visit_relationship_nodes(const ZipReader& zip, std::string_view rels_path, std::string_view label,
                                               std::string_view context, Fn&& fn) {
  return visit_relationship_nodes(zip, rels_path, label, context, &CallRelationshipVisit<std::remove_reference_t<Fn>>,
                                  const_cast<void*>(static_cast<const void*>(&fn)));
}

/// `visit_relationship_nodes` for the OOXML reader, which is the common
/// caller and always reports `context=ooxml_reader`.
template <typename Fn>
Expected<void, Error> visit_relationship_nodes(const ZipReader& zip, std::string_view rels_path, std::string_view label,
                                               Fn&& fn) {
  return visit_relationship_nodes(zip, rels_path, label, "ooxml_reader", std::forward<Fn>(fn));
}

/// A relationship's target part. An External target names no part: it is kept as written, never resolved, and
/// reads as a part the package does not carry.
struct PartTarget {
  std::string path;
  bool external = false;
};

/// Resolves `rel`'s target against `base_dir`, or keeps it as written when the relationship is External.
inline Expected<PartTarget, Error> resolve_part_target(const pugi::xml_node& rel, std::string_view base_dir) {
  PartTarget out;
  const std::string_view target = rel.attribute("Target").value();
  out.external = is_external_relationship(rel);
  if (out.external) {
    out.path.assign(target);
  } else {
    ASSIGN_OR_RETURN(out.path, resolve_relative_path(base_dir, target));
  }
  return out;
}

/// Whether the package carries `target`'s part. An External target never does.
inline bool has_part(const ZipReader& zip, const PartTarget& target) {
  return !target.external && zip.has_entry(target.path);
}

/// Resolves every relationship of `rel_type` in `doc` against `base_dir`, in
/// document order. Relationships without a `Target` are skipped.
inline Expected<std::vector<PartTarget>, Error> collect_relationship_targets(const pugi::xml_document& doc,
                                                                             std::string_view base_dir,
                                                                             std::string_view rel_type) {
  std::vector<PartTarget> targets;
  RETURN_IF_ERROR(visit_relationship_nodes(doc, [&](const pugi::xml_node& rel) -> Expected<void, Error> {
    const std::string_view target = rel.attribute("Target").value();
    if (!target.empty() && std::string_view(rel.attribute("Type").value()) == rel_type) {
      ASSIGN_OR_RETURN(auto resolved, resolve_part_target(rel, base_dir));
      targets.push_back(std::move(resolved));
    }
    return Expected<void, Error>::Ok();
  }));
  return targets;
}

/// Captures `rel` verbatim as an `UnknownRelationship`: an in-package target
/// is resolved against `base_dir`, an external one is kept as written.
inline Expected<UnknownRelationship, Error> make_unknown_relationship(const pugi::xml_node& rel,
                                                                      std::string_view base_dir) {
  UnknownRelationship entry;
  entry.id = rel.attribute("Id").value();
  entry.type = rel.attribute("Type").value();
  ASSIGN_OR_RETURN(PartTarget target, resolve_part_target(rel, base_dir));
  entry.target = std::move(target.path);
  entry.target_external = target.external;
  return entry;
}

}  // namespace ooxml
}  // namespace io
}  // namespace formulon

#endif  // FORMULON_IO_OOXML_RELS_WALKER_H_
