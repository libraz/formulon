#include "drawing/drawing_xml.h"

#include <cstring>
#include <string_view>
#include <unordered_map>
#include <utility>

#include "io/ooxml/package_validator.h"
#include "io/ooxml/part_dom.h"
#include "io/ooxml_defs.h"
#include "io/xml_utils.h"
#include "io/xsd_bool.h"
#include "passthrough_part.h"
#include "sheet.h"
#include "unknown_relationship.h"
#include "utils/status_macros.h"
#include "utils/strings.h"
#include "workbook.h"

namespace formulon {
namespace {

Error unparseable(std::string_view what, std::string_view detail) {
  return make_error(FormulonErrorCode::kIoDrawingUnparseable, std::string(what), std::string(detail));
}

constexpr std::string_view kSlicerUri = "http://schemas.microsoft.com/office/drawing/2010/slicer";

bool is_anchor(const pugi::xml_node& node) {
  const std::string_view name = local_name(node);
  return name == "twoCellAnchor" || name == "oneCellAnchor" || name == "absoluteAnchor";
}

}  // namespace

DrawingObjectKind content_kind(const pugi::xml_node& content) {
  const std::string_view name = local_name(content);
  if (name == "pic") {
    return DrawingObjectKind::kPicture;
  }
  if (name == "sp") {
    return DrawingObjectKind::kShape;
  }
  if (name == "grpSp") {
    return DrawingObjectKind::kGroup;
  }
  if (name == "cxnSp") {
    return DrawingObjectKind::kConnector;
  }
  if (name == "graphicFrame") {
    const std::string_view uri = child_local(child_local(content, "graphic"), "graphicData").attribute("uri").value();
    return strings::ends_with(uri, "/chart") || strings::ends_with(uri, "/chartex") ? DrawingObjectKind::kChart
                                                                                    : DrawingObjectKind::kGraphicFrame;
  }
  return DrawingObjectKind::kOther;
}

namespace {

// The object's own `a:xfrm`: a child of the content (graphic frames) or of
// its shape-properties element.
pugi::xml_node content_xfrm(const pugi::xml_node& content) {
  for (pugi::xml_node child = content.first_child(); child; child = child.next_sibling()) {
    const std::string_view name = local_name(child);
    if (name == "xfrm") {
      return child;
    }
    if (name == "spPr" || name == "grpSpPr") {
      return child_local(child, "xfrm");
    }
  }
  return {};
}

pugi::xml_attribute attr_local(const pugi::xml_node& node, std::string_view name) {
  for (pugi::xml_attribute attr = node.first_attribute(); attr; attr = attr.next_attribute()) {
    const char* colon = std::strchr(attr.name(), ':');
    if (std::string_view(colon != nullptr ? colon + 1 : attr.name()) == name) {
      return attr;
    }
  }
  return {};
}

// The `c:chart` / `cx:chart` element of a chart frame, looking through an
// `mc:AlternateContent` inside `a:graphicData`.
pugi::xml_node frame_chart(const pugi::xml_node& content) {
  const pugi::xml_node data = child_local(child_local(content, "graphic"), "graphicData");
  if (const pugi::xml_node chart = child_local(data, "chart")) {
    return chart;
  }
  return child_local(child_local(child_local(data, "AlternateContent"), "Choice"), "chart");
}

}  // namespace

pugi::xml_node find_descendant(const pugi::xml_node& node, std::string_view name) {
  return node.find_node(
      [name](const pugi::xml_node& child) { return child.type() == pugi::node_element && local_name(child) == name; });
}

std::string relative_target(std::string_view from_dir, std::string_view target) {
  const std::string dir = std::string(from_dir) + "/";
  std::size_t common = 0;
  for (std::size_t i = 0; i < dir.size() && i < target.size() && dir[i] == target[i]; ++i) {
    if (dir[i] == '/') {
      common = i + 1;
    }
  }
  std::string out;
  for (std::size_t i = common; i < dir.size(); ++i) {
    if (dir[i] == '/') {
      out.append("../");
    }
  }
  out.append(target.substr(common));
  return out;
}

Expected<void, Error> parse_drawing_part(const std::vector<std::uint8_t>& bytes, pugi::xml_document& doc) {
  if (!io::load_xml_buffer(doc, bytes, "drawing", "drawing")) {
    return unparseable("Drawing part is not well-formed XML", {});
  }
  if (local_name(doc.document_element()) != "wsDr") {
    return unparseable("Drawing part root is not wsDr", doc.document_element().name());
  }
  return Expected<void, Error>::Ok();
}

std::vector<pugi::xml_node> drawing_anchors(const pugi::xml_node& root, bool include_fallback) {
  std::vector<pugi::xml_node> anchors;
  for (pugi::xml_node child = root.first_child(); child; child = child.next_sibling()) {
    if (is_anchor(child)) {
      anchors.push_back(child);
      continue;
    }
    if (local_name(child) != "AlternateContent") {
      continue;
    }
    bool first_choice = true;
    for (pugi::xml_node branch = child.first_child(); branch; branch = branch.next_sibling()) {
      const std::string_view name = local_name(branch);
      const bool take = include_fallback || (name == "Choice" && first_choice);
      first_choice = first_choice && name != "Choice";
      if (!take) {
        continue;
      }
      for (pugi::xml_node inner = branch.first_child(); inner; inner = inner.next_sibling()) {
        if (is_anchor(inner)) {
          anchors.push_back(inner);
        }
      }
    }
  }
  return anchors;
}

pugi::xml_node anchor_content(const pugi::xml_node& anchor) {
  for (pugi::xml_node child = anchor.first_child(); child; child = child.next_sibling()) {
    if (child.type() != pugi::node_element) {
      continue;
    }
    const std::string_view name = local_name(child);
    if (name == "from" || name == "to" || name == "ext" || name == "pos" || name == "clientData") {
      continue;
    }
    if (name == "AlternateContent") {
      return child_local(child_local(child, "Choice"), "");
    }
    return child;
  }
  return {};
}

pugi::xml_node anchor_cnvpr(const pugi::xml_node& anchor) {
  return content_cnvpr(anchor_content(anchor));
}

std::uint32_t drawing_element_id(const pugi::xml_node& node) {
  return io::parse_dml_u32(node.attribute("id").value()).value_or(0);
}

pugi::xml_node content_cnvpr(const pugi::xml_node& content) {
  for (pugi::xml_node child = content.first_child(); child; child = child.next_sibling()) {
    const std::string_view name = local_name(child);
    if (name.size() > 4 && name.substr(0, 2) == "nv" && name.substr(name.size() - 2) == "Pr") {
      return child_local(child, "cNvPr");
    }
  }
  return {};
}

namespace {

using RelationshipTargetIndex = std::unordered_map<std::string_view, const io::ooxml::DrawingRel*>;

RelationshipTargetIndex index_drawing_relationships(const std::vector<io::ooxml::DrawingRel>& rels) {
  RelationshipTargetIndex index;
  index.reserve(rels.size());
  for (const io::ooxml::DrawingRel& rel : rels) {
    if (!rel.external && !rel.id.empty()) {
      index.insert_or_assign(std::string_view(rel.id), &rel);
    }
  }
  return index;
}

DrawingObject read_drawing_object_fields(const pugi::xml_node& anchor) {
  DrawingObject obj;
  const std::string_view anchor_name = local_name(anchor);
  if (anchor_name == "oneCellAnchor") {
    obj.anchor_kind = AnchorKind::kOneCell;
    obj.edit_as = EditAs::kOneCell;
  } else if (anchor_name == "absoluteAnchor") {
    obj.anchor_kind = AnchorKind::kAbsolute;
    obj.edit_as = EditAs::kAbsolute;
    const pugi::xml_node pos = child_local(anchor, "pos");
    obj.from.col_off = io::attr_i64(pos, "x");
    obj.from.row_off = io::attr_i64(pos, "y");
  } else {
    const std::string_view edit_as = anchor.attribute("editAs").value();
    obj.edit_as = edit_as == edit_as_token(EditAs::kOneCell)    ? EditAs::kOneCell
                  : edit_as == edit_as_token(EditAs::kAbsolute) ? EditAs::kAbsolute
                                                                : EditAs::kTwoCell;
    obj.to = read_anchor_point(child_local(anchor, "to"));
  }
  if (obj.anchor_kind != AnchorKind::kAbsolute) {
    obj.from = read_anchor_point(child_local(anchor, "from"));
  }
  const pugi::xml_node content = anchor_content(anchor);
  obj.kind = content_kind(content);
  // A picture's own size is its unrotated `a:xfrm/a:ext`; the anchor box may be rotated.
  const pugi::xml_node xfrm_ext = child_local(content_xfrm(content), "ext");
  pugi::xml_node ext = obj.kind == DrawingObjectKind::kPicture && xfrm_ext ? xfrm_ext : child_local(anchor, "ext");
  if (!ext) {
    ext = xfrm_ext;
  }
  obj.cx = io::attr_i64(ext, "cx");
  obj.cy = io::attr_i64(ext, "cy");
  const pugi::xml_node cnvpr = anchor_cnvpr(anchor);
  obj.object_id = drawing_element_id(cnvpr);
  obj.name = cnvpr.attribute("name").value();
  obj.descr = cnvpr.attribute("descr").value();
  obj.hidden = io::read_xsd_bool(cnvpr, "hidden", false);
  if (obj.kind == DrawingObjectKind::kPicture) {
    obj.image_rel_id = attr_local(find_descendant(content, "blip"), "embed").value();
  }
  return obj;
}

}  // namespace

DrawingObject read_drawing_object(const pugi::xml_node& anchor, const std::vector<io::ooxml::DrawingRel>& rels) {
  DrawingObject obj = read_drawing_object_fields(anchor);
  if (obj.kind == DrawingObjectKind::kPicture) {
    for (const io::ooxml::DrawingRel& rel : rels) {
      if (!rel.external && !obj.image_rel_id.empty() && rel.id == obj.image_rel_id) {
        obj.media_path = rel.target;
      }
    }
  }
  return obj;
}

pugi::xml_node find_drawing_object(const pugi::xml_node& root, std::uint32_t object_id,
                                   bool (*kind_ok)(DrawingObjectKind)) {
  for (const pugi::xml_node& anchor : drawing_anchors(root, false)) {
    const DrawingObject obj = read_drawing_object_fields(anchor);
    if (kind_ok(obj.kind) && obj.object_id == object_id) {
      return anchor;
    }
  }
  return {};
}

pugi::xml_node find_drawing_object(const pugi::xml_node& root, std::uint32_t object_id,
                                   bool (*anchor_ok)(const pugi::xml_node& anchor, DrawingObjectKind kind)) {
  for (const pugi::xml_node& anchor : drawing_anchors(root, false)) {
    const DrawingObject obj = read_drawing_object_fields(anchor);
    if (obj.object_id == object_id && anchor_ok(anchor, obj.kind)) {
      return anchor;
    }
  }
  return {};
}

bool is_slicer_frame(const pugi::xml_node& anchor) {
  const pugi::xml_node content = anchor_content(anchor);
  return local_name(content) == "graphicFrame" &&
         std::string_view(child_local(child_local(content, "graphic"), "graphicData").attribute("uri").value()) ==
             kSlicerUri;
}

std::vector<DrawingObject> read_drawing_objects(const pugi::xml_document& doc,
                                                const std::vector<io::ooxml::DrawingRel>& rels) {
  std::vector<DrawingObject> objects;
  const RelationshipTargetIndex relation_index = index_drawing_relationships(rels);
  for (const pugi::xml_node& anchor : drawing_anchors(doc.document_element(), false)) {
    DrawingObject obj = read_drawing_object_fields(anchor);
    if (obj.kind == DrawingObjectKind::kPicture && !obj.image_rel_id.empty()) {
      const auto relation = relation_index.find(obj.image_rel_id);
      if (relation != relation_index.end()) {
        obj.media_path = relation->second->target;
      }
    }
    objects.push_back(std::move(obj));
  }
  return objects;
}

namespace {

Expected<const Sheet*, Error> checked_sheet(const Workbook& wb, std::size_t sheet) {
  if (sheet >= wb.sheet_count()) {
    return make_error(FormulonErrorCode::kInvalidArgument, "sheet_index must be less than the sheet count");
  }
  return &wb.sheet(sheet);
}

}  // namespace

Expected<std::string, Error> sheet_drawing_path(const Workbook& wb, std::size_t sheet) {
  ASSIGN_OR_RETURN(const Sheet* sheet_ptr, checked_sheet(wb, sheet));
  const Sheet& ws = *sheet_ptr;
  if (!ws.drawing_rel_target().empty()) {
    return ws.drawing_rel_target();
  }
  for (const UnknownRelationship& rel : ws.unknown_relationships()) {
    if (rel.type == io::kRelDrawing && !rel.target_external) {
      return rel.target;
    }
  }
  if (ws.is_opaque_ooxml_sheet()) {
    ASSIGN_OR_RETURN(std::vector<io::ooxml::DrawingRel> rels, load_part_rels(wb, ws.opaque_ooxml_part_path()));
    for (const io::ooxml::DrawingRel& rel : rels) {
      if (rel.type == io::kRelDrawing && !rel.external) {
        return rel.target;
      }
    }
  }
  return std::string();
}

Expected<void, Error> load_drawing_part(const Workbook& wb, std::string_view path, pugi::xml_document& doc) {
  const PassthroughPart* part = io::ooxml::find_passthrough_part(wb, path);
  if (part == nullptr) {
    return unparseable("Drawing part is missing", path);
  }
  return parse_drawing_part(part->bytes, doc);
}

Expected<std::string, Error> editable_drawing_path(const Workbook& wb, std::size_t sheet) {
  ASSIGN_OR_RETURN(const Sheet* sheet_ptr, checked_sheet(wb, sheet));
  const Sheet& ws = *sheet_ptr;
  for (const UnknownRelationship& rel : ws.unknown_relationships()) {
    if (rel.type == io::kRelDrawing) {
      return unparseable("Drawing retained from an xlsb package is not editable", ws.name());
    }
  }
  if (ws.is_opaque_ooxml_sheet()) {
    return make_error(FormulonErrorCode::kInvalidArgument, "Only a worksheet's drawing is editable");
  }
  return ws.drawing_rel_target();
}

Expected<std::vector<io::ooxml::DrawingRel>, Error> load_part_rels(const Workbook& wb, std::string_view part_path) {
  const PassthroughPart* rels = io::ooxml::find_passthrough_part(wb, io::ooxml::rels_path_for_part(part_path));
  if (rels == nullptr) {
    return std::vector<io::ooxml::DrawingRel>{};
  }
  return io::ooxml::parse_part_rels(rels->bytes, io::ooxml::dir_of(part_path));
}

namespace {

// Appends the chart frames of `content`: the content itself, or the frames a group holds at any depth.
void collect_chart_frames(const pugi::xml_node& content, std::vector<pugi::xml_node>& out) {
  const DrawingObjectKind kind = content_kind(content);
  if (kind == DrawingObjectKind::kChart) {
    out.push_back(content);
    return;
  }
  if (kind != DrawingObjectKind::kGroup) {
    return;
  }
  for (pugi::xml_node child = content.first_child(); child; child = child.next_sibling()) {
    if (child.type() != pugi::node_element) {
      continue;
    }
    collect_chart_frames(
        local_name(child) == "AlternateContent" ? child_local(child_local(child, "Choice"), "") : child, out);
  }
}

}  // namespace

Expected<std::vector<ChartPartRef>, Error> list_chart_parts(const Workbook& wb, std::size_t sheet) {
  ASSIGN_OR_RETURN(std::string path, sheet_drawing_path(wb, sheet));
  std::vector<ChartPartRef> charts;
  if (path.empty()) {
    return charts;
  }
  pugi::xml_document doc;
  RETURN_IF_ERROR(load_drawing_part(wb, path, doc));
  ASSIGN_OR_RETURN(std::vector<io::ooxml::DrawingRel> rels, load_part_rels(wb, path));
  const RelationshipTargetIndex relation_index = index_drawing_relationships(rels);
  std::vector<pugi::xml_node> frames;
  for (const pugi::xml_node& anchor : drawing_anchors(doc.document_element(), false)) {
    collect_chart_frames(anchor_content(anchor), frames);
  }
  for (const pugi::xml_node& content : frames) {
    ChartPartRef ref;
    ref.object_id = drawing_element_id(content_cnvpr(content));
    ref.is_chartex = strings::ends_with(
        child_local(child_local(content, "graphic"), "graphicData").attribute("uri").value(), "/chartex");
    const std::string_view rid = attr_local(frame_chart(content), "id").value();
    if (!rid.empty()) {
      const auto relation = relation_index.find(rid);
      if (relation != relation_index.end()) {
        ref.part_path = relation->second->target;
      }
    }
    charts.push_back(std::move(ref));
  }
  return charts;
}

Expected<std::vector<SheetChartPartRef>, Error> all_chart_parts(const Workbook& wb) {
  std::vector<SheetChartPartRef> charts;
  for (std::size_t sheet = 0; sheet < wb.sheet_count(); ++sheet) {
    auto refs = list_chart_parts(wb, sheet);
    if (!refs) {
      continue;
    }
    for (ChartPartRef& ref : refs.value()) {
      charts.push_back(SheetChartPartRef{sheet, std::move(ref)});
    }
  }
  return charts;
}

AnchorPoint read_anchor_point(const pugi::xml_node& marker) {
  AnchorPoint point;
  // Marker text reads like a DrawingML attribute.
  point.col = io::parse_dml_u32(child_local(marker, "col").child_value()).value_or(0);
  point.col_off = io::parse_xml_i64(child_local(marker, "colOff").child_value()).value_or(0);
  point.row = io::parse_dml_u32(child_local(marker, "row").child_value()).value_or(0);
  point.row_off = io::parse_xml_i64(child_local(marker, "rowOff").child_value()).value_or(0);
  return point;
}

void write_anchor_point(const pugi::xml_node& marker, const AnchorPoint& point) {
  child_local(marker, "col").text().set(point.col);
  child_local(marker, "colOff").text().set(static_cast<long long>(point.col_off));
  child_local(marker, "row").text().set(point.row);
  child_local(marker, "rowOff").text().set(static_cast<long long>(point.row_off));
}

const char* anchor_tag(AnchorKind kind) {
  return kind == AnchorKind::kOneCell   ? "oneCellAnchor"
         : kind == AnchorKind::kTwoCell ? "twoCellAnchor"
                                        : "absoluteAnchor";
}

const char* edit_as_token(EditAs edit_as) {
  return edit_as == EditAs::kOneCell ? "oneCell" : edit_as == EditAs::kAbsolute ? "absolute" : "twoCell";
}

void write_edit_as(pugi::xml_node anchor, EditAs edit_as) {
  if (edit_as == EditAs::kTwoCell) {
    anchor.remove_attribute("editAs");
    return;
  }
  pugi::xml_attribute attr = anchor.attribute("editAs");
  (attr ? attr : anchor.append_attribute("editAs")).set_value(edit_as_token(edit_as));
}

}  // namespace formulon
