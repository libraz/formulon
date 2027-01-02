#include "drawing/drawing_edit_internal.h"

#include <algorithm>
#include <limits>
#include <optional>
#include <string_view>
#include <utility>
#include <vector>

#include "drawing/drawing_geometry.h"
#include "drawing/shape_default_names.h"
#include "drawing/slicer_edit.h"
#include "io/ooxml/package_validator.h"
#include "io/ooxml/part_dom.h"
#include "io/ooxml/part_graph.h"
#include "io/ooxml/relationship_writer.h"
#include "io/ooxml/relationship_xml.h"
#include "io/xml_utils.h"
#include "new_workbook_defaults.h"
#include "passthrough_part.h"
#include "sheet.h"
#include "unknown_relationship.h"
#include "utils/resource_budget.h"
#include "utils/status_macros.h"
#include "utils/strings.h"
#include "workbook.h"

namespace formulon {
namespace drawing_edit {

namespace {

constexpr const char* kEmptyRels =
    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"/>";

}  // namespace

void for_each_element(const pugi::xml_node& node, ElementVisit visit, void* ctx) {
  node.find_node([visit, ctx](const pugi::xml_node& child) {
    if (child.type() == pugi::node_element) {
      visit(ctx, child);
    }
    return false;
  });
}

void for_each_cnvpr(const pugi::xml_node& node, ElementVisit visit, void* ctx) {
  node.find_node([visit, ctx](const pugi::xml_node& child) {
    if (child.type() == pugi::node_element && local_name(child) == "cNvPr") {
      visit(ctx, child);
    }
    return false;
  });
}

Error refuse_object(const pugi::xml_node& root, std::uint32_t object_id, const char* message) {
  return find_drawing_object(root, object_id, any_kind) ? invalid(message) : not_found(message);
}

Expected<std::string, Error> load_object_drawing(const Workbook& wb, std::size_t sheet, pugi::xml_document& doc,
                                                 const char* missing) {
  ASSIGN_OR_RETURN(std::string path, editable_drawing_path(wb, sheet));
  if (path.empty()) {
    return not_found(missing);
  }
  RETURN_IF_ERROR(load_drawing_part(wb, path, doc));
  return path;
}

Expected<std::uint32_t, Error> allocate_drawing_id(Sheet& sheet, const pugi::xml_document& doc) {
  std::vector<std::uint32_t> used;
  for_each_cnvpr(doc, [&used](const pugi::xml_node& node) { used.push_back(drawing_element_id(node)); });
  std::uint32_t id = std::max(sheet.next_drawing_id(), 2U);
  while (id != std::numeric_limits<std::uint32_t>::max() && std::find(used.begin(), used.end(), id) != used.end()) {
    ++id;
  }
  if (id == std::numeric_limits<std::uint32_t>::max()) {
    return make_error(FormulonErrorCode::kPreconditionFailed, "The drawing's object id space is exhausted");
  }
  sheet.set_next_drawing_id(id + 1U);
  return id;
}

namespace {

const char* kind_word(const NewWorkbookDefaults& row, DrawingObjectKind kind) {
  return kind == DrawingObjectKind::kChart     ? row.chart_word
         : kind == DrawingObjectKind::kPicture ? row.picture_word
                                               : nullptr;
}

}  // namespace

std::string default_drawing_name(const Workbook& wb, DrawingObjectKind kind, std::uint32_t id) {
  const char* word = kind_word(new_workbook_defaults(wb.excel_profile().locale), kind);
  return word == nullptr ? std::string() : std::string(word) + " " + std::to_string(id - 1U);
}

bool is_default_drawing_name(const Workbook& wb, DrawingObjectKind kind, std::string_view name) {
  return is_word_and_number(name, kind_word(new_workbook_defaults(wb.excel_profile().locale), kind)) ||
         is_word_and_number(name, kind_word(new_workbook_defaults(ExcelLocale::kEnUS), kind));
}

bool is_rel_attr(std::string_view name) {
  return name.find(':') != std::string_view::npos && !strings::starts_with(name, "xmlns:");
}

std::vector<std::string> relationship_refs(const pugi::xml_node& node) {
  std::vector<std::string> used;
  const auto collect = [&used](const pugi::xml_node& element) {
    for (pugi::xml_attribute attr = element.first_attribute(); attr; attr = attr.next_attribute()) {
      if (is_rel_attr(attr.name())) {
        used.emplace_back(attr.value());
      }
    }
  };
  collect(node);
  for_each_element(node, collect);
  return used;
}

std::string unused_part_path(const Workbook& wb, const std::string& stem, const char* suffix,
                             const std::vector<std::string>& reserved) {
  for (std::uint32_t n = 1;; ++n) {
    const std::string base = stem + std::to_string(n) + ".";
    const bool taken =
        std::any_of(wb.passthrough_parts().begin(), wb.passthrough_parts().end(),
                    [&](const PassthroughPart& part) { return strings::starts_with(part.path, base); }) ||
        std::any_of(reserved.begin(), reserved.end(),
                    [&](const std::string& path) { return strings::starts_with(path, base); });
    if (!taken) {
      return base + suffix;
    }
  }
}

Expected<void, Error> check_package_growth(const Workbook& wb, std::size_t extra_parts, std::size_t extra_bytes) {
  std::size_t total_bytes = extra_bytes;
  for (const PassthroughPart& part : wb.passthrough_parts()) {
    total_bytes += part.bytes.size();
  }
  return check_package_limits(wb.passthrough_parts().size() + wb.sheet_count() + extra_parts + 2U, total_bytes);
}

Expected<void, Error> prepare_drawing(const Workbook& wb, std::string& path, pugi::xml_document& doc) {
  if (path.empty()) {
    path = unused_part_path(wb, "xl/drawings/drawing", "xml");
    doc.append_child("xdr:wsDr");
    return Expected<void, Error>::Ok();
  }
  return load_drawing_part(wb, path, doc);
}

namespace {

// Removes the relationships of `rels_doc` no element of the drawing names (`used`), and the parts they
// leave unreferenced.
Expected<void, Error> drop_unused_rels(Workbook& wb, const std::string& rels_path, pugi::xml_document& rels_doc,
                                       const std::vector<io::ooxml::DrawingRel>& rels,
                                       const std::vector<std::string>& used) {
  std::vector<std::string> candidates;
  pugi::xml_node root = io::ooxml::relationship_root(rels_doc);
  if (!root) {
    return unparseable("Drawing rels part has an invalid Relationships root", rels_path);
  }
  for (pugi::xml_node rel = root.first_child(); rel;) {
    pugi::xml_node next = rel.next_sibling();
    if (!io::ooxml::is_relationship_element(rel, root)) {
      rel = next;
      continue;
    }
    const std::string id = rel.attribute("Id").value();
    if (std::find(used.begin(), used.end(), id) == used.end()) {
      for (const io::ooxml::DrawingRel& entry : rels) {
        if (entry.id == id && !entry.external) {
          candidates.push_back(entry.target);
        }
      }
      root.remove_child(rel);
    }
    rel = next;
  }
  RETURN_IF_ERROR(io::ooxml::store_part_dom(wb, rels_path, rels_doc));
  io::ooxml::remove_orphans(wb, std::move(candidates));
  return Expected<void, Error>::Ok();
}

}  // namespace

Expected<void, Error> drop_objects(Workbook& wb, std::size_t sheet, const std::string& path, pugi::xml_document& doc,
                                   const std::vector<pugi::xml_node>& tops) {
  ASSIGN_OR_RETURN(std::vector<io::ooxml::DrawingRel> rels, load_part_rels(wb, path));
  std::vector<std::uint32_t> gone;
  for (const pugi::xml_node& top : tops) {
    for_each_cnvpr(top, [&gone](const pugi::xml_node& node) { gone.push_back(drawing_element_id(node)); });
    top.parent().remove_child(top);
  }
  // A connector glued to a removed object loses that end, as in Excel; an id still present (a restored copy) keeps it.
  for_each_cnvpr(doc.document_element(), [&gone](const pugi::xml_node& node) {
    gone.erase(std::remove(gone.begin(), gone.end(), drawing_element_id(node)), gone.end());
  });
  std::vector<pugi::xml_node> dangling;
  for_each_element(doc.document_element(), [&gone, &dangling](const pugi::xml_node& node) {
    const std::string_view name = local_name(node);
    if ((name == "stCxn" || name == "endCxn") &&
        std::find(gone.begin(), gone.end(), drawing_element_id(node)) != gone.end()) {
      dangling.push_back(node);
    }
  });
  for (const pugi::xml_node& node : dangling) {
    node.parent().remove_child(node);
  }
  const std::vector<std::string> used = relationship_refs(doc);
  RETURN_IF_ERROR(io::ooxml::store_part_dom(wb, path, doc));
  const std::string rels_path = io::ooxml::rels_path_for_part(path);
  pugi::xml_document rels_doc;
  if (!rels.empty() && io::ooxml::load_part_dom(wb, rels_path, "drawing", rels_doc)) {
    RETURN_IF_ERROR(drop_unused_rels(wb, rels_path, rels_doc, rels, used));
  }
  if (doc.document_element() && !io::has_element_child(doc.document_element())) {
    std::string part = path;  // `path` may be the sheet's own link, cleared next.
    wb.sheet(sheet).set_drawing_rel_target({});
    io::ooxml::remove_orphans(wb, {std::move(part)});
  }
  return Expected<void, Error>::Ok();
}

Expected<void, Error> add_empty_part(Workbook& wb, const std::string& path, const char* content_type) {
  if (io::ooxml::find_passthrough_part(wb, path) != nullptr) {
    return Expected<void, Error>::Ok();
  }
  // Asked before the part exists: `store_part_dom` would refuse its content and leave it empty.
  RETURN_IF_ERROR(io::check_xml_memory());
  return wb.add_passthrough_part(PassthroughPart(path, content_type, {}));
}

Expected<void, Error> write_part_dom(Workbook& wb, const std::string& path, const char* content_type,
                                     const pugi::xml_document& doc) {
  RETURN_IF_ERROR(add_empty_part(wb, path, content_type));
  return io::ooxml::store_part_dom(wb, path, doc);
}

std::vector<std::uint8_t> part_bytes(const Workbook& wb, const std::string& path) {
  const PassthroughPart* part = io::ooxml::find_passthrough_part(wb, path);
  return part != nullptr ? part->bytes : std::vector<std::uint8_t>();
}

void ensure_default_content_type(Workbook& wb, const char* extension, const char* content_type) {
  for (const DefaultContentType& def : wb.default_content_types()) {
    if (def.extension == extension) {
      return;
    }
  }
  std::vector<DefaultContentType> defaults = wb.default_content_types();
  defaults.push_back({extension, content_type});
  wb.set_default_content_types(std::move(defaults));
}

bool cell_in_range(std::uint32_t row, std::uint32_t col) {
  return row < Sheet::kMaxRows && col < Sheet::kMaxCols;
}

bool anchor_point_in_range(const AnchorPoint& p) {
  return in_emu_range(p.row_off) && in_emu_range(p.col_off) && cell_in_range(p.row, p.col);
}

pugi::xml_node top_of(const pugi::xml_node& root, pugi::xml_node node) {
  while (node.parent() != root) {
    node = node.parent();
  }
  return node;
}

std::size_t list_index_of(const pugi::xml_node& root, const std::vector<pugi::xml_node>& items,
                          const pugi::xml_node& top) {
  std::size_t index = 0;
  while (top_of(root, items[index]) != top) {
    ++index;
  }
  return index;
}

void append_marker_parts(pugi::xml_node marker, const std::string& prefix) {
  for (const char* part : {"col", "colOff", "row", "rowOff"}) {
    marker.append_child((prefix + part).c_str());
  }
}

pugi::xml_node insertion_point(const pugi::xml_node& root, const pugi::xml_node& moving, std::size_t index) {
  std::size_t n = 0;
  for (const pugi::xml_node& item : drawing_anchors(root, false)) {
    const pugi::xml_node top = top_of(root, item);
    if (top != moving && n++ == index) {
      return top;
    }
  }
  return {};
}

namespace {

// Writes marker `tag`, creating it after `after` (or first) when absent.
pugi::xml_node put_marker(pugi::xml_node anchor, const pugi::xml_node& after, const char* tag, const AnchorPoint& p) {
  pugi::xml_node marker = child_local(anchor, tag);
  if (!marker) {
    const std::string pre(io::qname_prefix_colon(anchor.name()));
    marker = after ? anchor.insert_child_after((pre + tag).c_str(), after) : anchor.prepend_child((pre + tag).c_str());
    append_marker_parts(marker, pre);
  }
  write_anchor_point(marker, p);
  return marker;
}

}  // namespace

pugi::xml_node object_xfrm(const pugi::xml_node& anchor) {
  return content_xfrm(anchor_content(anchor));
}

bool swaps_box(const pugi::xml_node& xfrm) {
  std::int64_t deg = io::attr_i32(xfrm, "rot") / 60000 % 360;
  deg = deg < 0 ? deg + 360 : deg;
  return (deg >= 45 && deg < 135) || (deg >= 225 && deg < 315);
}

void place_anchor(pugi::xml_node anchor, const Placement& p) {
  const DrawingObject current = read_drawing_object(anchor, {});
  const bool two = p.kind == AnchorKind::kTwoCell;
  if (current.anchor_kind != p.kind) {
    anchor.set_name((std::string(io::qname_prefix_colon(anchor.name())) + anchor_tag(p.kind)).c_str());
    anchor.remove_attribute("editAs");
    for (const char* name : {"pos", "ext", "to"}) {
      anchor.remove_child(child_local(anchor, name));
    }
  }
  // An absent `editAs` means twoCell, so a converted anchor starts there.
  const EditAs edit_as = current.anchor_kind == AnchorKind::kTwoCell ? current.edit_as : EditAs::kTwoCell;
  if (two && p.edit_as != edit_as) {
    write_edit_as(anchor, p.edit_as);
  }
  if (p.kind == AnchorKind::kAbsolute) {
    // Only an absolute anchor stays absolute; a stored one may lack its `xdr:pos` or `xdr:ext`.
    const std::string xp(io::qname_prefix_colon(anchor.name()));
    pugi::xml_node pos = child_local(anchor, "pos");
    if (!pos) {
      pos = anchor.prepend_child((xp + "pos").c_str());
    }
    io::set_attr(pos, "x", p.from.col_off);
    io::set_attr(pos, "y", p.from.row_off);
    pugi::xml_node ext = child_local(anchor, "ext");
    if (!ext) {
      ext = anchor.insert_child_after((xp + "ext").c_str(), pos);
    }
    io::set_attr(ext, "cx", p.box_w);
    io::set_attr(ext, "cy", p.box_h);
  } else if (const pugi::xml_node from = put_marker(anchor, {}, "from", p.from); two) {
    put_marker(anchor, from, "to", p.to);
  } else {
    pugi::xml_node ext = child_local(anchor, "ext");
    if (!ext) {
      ext = anchor.insert_child_after((std::string(io::qname_prefix_colon(anchor.name())) + "ext").c_str(), from);
    }
    io::set_attr(ext, "cx", p.box_w);
    io::set_attr(ext, "cy", p.box_h);
  }
  const pugi::xml_node xfrm = object_xfrm(anchor);
  if (const pugi::xml_node off = child_local(xfrm, "off")) {
    io::set_attr(off, "x", p.off_x);
    io::set_attr(off, "y", p.off_y);
  }
  if (const pugi::xml_node ext = child_local(xfrm, "ext")) {
    io::set_attr(ext, "cx", p.cx);
    io::set_attr(ext, "cy", p.cy);
  }
}

void rebox_after_rotation(const Workbook& wb, std::size_t sheet, pugi::xml_node anchor, bool was_swapped) {
  const pugi::xml_node xfrm = object_xfrm(anchor);
  const pugi::xml_node off = child_local(xfrm, "off");
  const pugi::xml_node ext = child_local(xfrm, "ext");
  const bool swap = swaps_box(xfrm);
  if (swap == was_swapped || !off || !ext) {
    return;
  }
  const DrawingObject obj = read_drawing_object(anchor, {});
  Placement p;
  p.kind = obj.anchor_kind;
  p.edit_as = obj.edit_as;
  p.off_x = io::attr_i64(off, "x");
  p.off_y = io::attr_i64(off, "y");
  p.cx = io::attr_i64(ext, "cx");
  p.cy = io::attr_i64(ext, "cy");
  p.box_w = swap ? p.cy : p.cx;
  p.box_h = swap ? p.cx : p.cy;
  // The box shares the frame's centre; a box reaching past the sheet origin starts at it.
  const std::int64_t left = std::max<std::int64_t>(0, p.off_x + (p.cx - p.box_w) / 2);
  const std::int64_t top = std::max<std::int64_t>(0, p.off_y + (p.cy - p.box_h) / 2);
  if (p.kind == AnchorKind::kAbsolute) {
    p.from.col_off = left;
    p.from.row_off = top;
  } else {
    const Geometry geo(wb, wb.sheet(sheet));
    (void)geo.advance(true, p.from.row, p.from.row_off, top);
    (void)geo.advance(false, p.from.col, p.from.col_off, left);
    p.to = p.from;
    (void)geo.advance(true, p.to.row, p.to.row_off, p.box_h);
    (void)geo.advance(false, p.to.col, p.to.col_off, p.box_w);
  }
  place_anchor(anchor, p);
}

std::string next_rel_id(const std::vector<io::ooxml::DrawingRel>& rels) {
  for (std::uint32_t n = 1;; ++n) {
    const std::string candidate = rel_id_text(n);
    if (std::none_of(rels.begin(), rels.end(),
                     [&candidate](const io::ooxml::DrawingRel& rel) { return rel.id == candidate; })) {
      return candidate;
    }
  }
}

Expected<void, Error> load_rels_doc(const Workbook& wb, const std::string& rels_path, pugi::xml_document& rels_doc) {
  if (io::ooxml::find_passthrough_part(wb, rels_path) != nullptr) {
    return io::ooxml::load_part_dom(wb, rels_path, "drawing", rels_doc);
  }
  rels_doc.load_string(kEmptyRels);
  return Expected<void, Error>::Ok();
}

void append_rel(pugi::xml_document& rels_doc, const std::string& id, std::string_view type, const std::string& target,
                bool external) {
  pugi::xml_node root = io::ooxml::relationship_root(rels_doc);
  pugi::xml_node node = root.append_child(io::ooxml::relationship_child_qname(root).c_str());
  node.append_attribute("Id").set_value(id.c_str());
  node.append_attribute("Type").set_value(std::string(type).c_str());
  node.append_attribute("Target").set_value(target.c_str());
  if (external) {
    node.append_attribute("TargetMode").set_value("External");
  }
}

}  // namespace drawing_edit

bool drawing_edit::is_slicer_object(const pugi::xml_node& anchor, DrawingObjectKind /*kind*/) {
  return is_slicer_frame(anchor);
}

std::optional<std::size_t> drawing_edit::slicer_index_of(const std::vector<SlicerInfo>& slicers,
                                                         std::uint32_t object_id) {
  for (std::size_t i = 0; i < slicers.size(); ++i) {
    if (slicers[i].object.object_id == object_id) {
      return i;
    }
  }
  return std::nullopt;
}

}  // namespace formulon
