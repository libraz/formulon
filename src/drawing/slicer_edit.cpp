#include "drawing/slicer_edit.h"

#include <algorithm>
#include <cstdint>
#include <memory>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_map>
#include <utility>
#include <vector>

#include "chart/chart_ns.h"
#include "drawing/drawing_edit.h"
#include "drawing/drawing_edit_internal.h"
#include "drawing/drawing_geometry.h"
#include "drawing/drawing_prefix.h"
#include "drawing/drawing_xml.h"
#include "io/ooxml/part_dom.h"
#include "io/ooxml/part_graph.h"
#include "io/ooxml/slicer_cache_part.h"
#include "io/ooxml_defs.h"
#include "io/xml_utils.h"
#include "passthrough_part.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_table.h"
#include "sheet.h"
#include "sheet_index_error.h"
#include "sheet_name.h"
#include "unknown_relationship.h"
#include "utils/function_ref.h"
#include "utils/name_syntax.h"
#include "utils/status_macros.h"
#include "utils/strings.h"
#include "workbook.h"

namespace formulon {
namespace {

constexpr std::string_view kRelSlicer = "http://schemas.microsoft.com/office/2007/relationships/slicer";
constexpr std::string_view kRelCache = io::ooxml::kSlicerCacheRelType;
constexpr std::string_view kRelTimelineCache = "http://schemas.microsoft.com/office/2011/relationships/timelineCache";
constexpr std::int64_t kDefaultRowHeight = 241300;
// @limit: excel Excel's slicer column-count bound (1..20000).
constexpr std::uint32_t kMaxColumnCount = 20000;

// Skeletons of the new parts and of the extension-list entries that point at them.
constexpr const char* kSlicersRoot =
    "<slicers xmlns=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\" "
    "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" mc:Ignorable=\"x\" "
    "xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"/>";
constexpr const char* kCacheRoot =
    "<slicerCacheDefinition xmlns=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\" "
    "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" mc:Ignorable=\"x\" "
    "xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><extLst><x:ext "
    "uri=\"{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}\" xmlns:x15=\"http://schemas.microsoft.com/office/spreadsheetml/"
    "2010/11/main\"><x15:tableSlicerCache/></x:ext></extLst></slicerCacheDefinition>";
constexpr const char* kDrawingRoot =
    "<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" "
    "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"/>";
constexpr const char* kSheetExt =
    "<ext uri=\"{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}\" xmlns:x15=\"http://schemas.microsoft.com/office/"
    "spreadsheetml/2010/11/main\"><x14:slicerList xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/"
    "9/main\"/></ext>";
constexpr const char* kBookExt =
    "<ext uri=\"{46BE6895-7355-4a93-B00E-2C351335B9C9}\" xmlns:x15=\"http://schemas.microsoft.com/office/"
    "spreadsheetml/2010/11/main\"><x15:slicerCaches xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/"
    "2009/9/main\"/></ext>";

using drawing_edit::anchor_point_in_range;
using drawing_edit::invalid;
using drawing_edit::kEmuLimit;
using io::ooxml::is_over_pivot_cache;
using io::ooxml::slicer_id_of;

Error unparseable(const char* message) {
  return make_error(FormulonErrorCode::kIoDrawingUnparseable, message);
}

bool is_element(const pugi::xml_node& node, std::string_view name) {
  return node.type() == pugi::node_element && local_name(node) == name;
}

// The `tableSlicerCache` of a loaded cache part; null for a pivot cache.
pugi::xml_node table_cache_of(const pugi::xml_document& doc) {
  return find_descendant(doc, "tableSlicerCache");
}

// The workbook's table-slicer caches in relationship order, each part parsed at most once per walk. A name resolves
// to the first loadable table cache carrying it.
class CacheIndex {
 public:
  struct Entry {
    std::string path;
    pugi::xml_document doc;
  };

  explicit CacheIndex(const Workbook& wb) : wb_(wb) {}

  const Entry* find(std::string_view name) {
    if (const auto hit = by_name_.find(name); hit != by_name_.end()) {
      return hit->second;
    }
    const std::vector<UnknownRelationship>& rels = wb_.unknown_workbook_rels();
    while (next_rel_ < rels.size()) {
      const UnknownRelationship& rel = rels[next_rel_++];
      if (rel.type != kRelCache || rel.target_external) {
        continue;
      }
      auto entry = std::make_unique<Entry>();
      if (!io::ooxml::load_part_dom(wb_, rel.target, "slicer", entry->doc) || !table_cache_of(entry->doc)) {
        continue;
      }
      entry->path = rel.target;
      const std::string_view entry_name = entry->doc.document_element().attribute("name").value();
      entries_.push_back(std::move(entry));
      // The first cache loaded under a name keeps it, as a front-to-back search would find it.
      by_name_.emplace(entry_name, entries_.back().get());
      if (name == entry_name) {
        return entries_.back().get();
      }
    }
    return nullptr;
  }

 private:
  const Workbook& wb_;
  std::size_t next_rel_ = 0;
  std::vector<std::unique_ptr<Entry>> entries_;
  // Keys view the attribute text inside each entry's document, which the unique_ptr keeps in place.
  std::unordered_map<std::string_view, const Entry*> by_name_;
};

// The drawing anchor holding the frame of the slicer called `name`.
pugi::xml_node find_frame(const pugi::xml_document& drawing, std::string_view name) {
  for (const pugi::xml_node& anchor : drawing_anchors(drawing.document_element(), false)) {
    if (anchor.find_node([name](const pugi::xml_node& node) {
          return is_element(node, "slicer") && name == node.attribute("name").value();
        })) {
      return anchor;
    }
  }
  return {};
}

// The anchors of `drawing` by the name of each slicer element inside them. The first anchor in document order keeps a
// name, so a lookup answers as `find_frame` does.
std::unordered_map<std::string, pugi::xml_node> frames_by_name(const pugi::xml_document& drawing) {
  std::unordered_map<std::string, pugi::xml_node> frames;
  for (const pugi::xml_node& anchor : drawing_anchors(drawing.document_element(), false)) {
    anchor.find_node([&frames, &anchor](const pugi::xml_node& node) {
      if (is_element(node, "slicer")) {
        frames.emplace(node.attribute("name").value(), anchor);
      }
      return false;
    });
  }
  return frames;
}

// One table slicer and the parts that hold it.
struct Slot {
  SlicerInfo info;
  std::uint32_t table_id = 0;
  std::uint32_t column_id = 0;
  std::string slicers_part;
  std::string cache_part;
};

Expected<void, Error> load_drawing(const Workbook& wb, std::size_t sheet, pugi::xml_document& drawing) {
  const std::string& path = wb.sheet(sheet).drawing_rel_target();
  if (path.empty()) {
    return Expected<void, Error>::Ok();
  }
  const PassthroughPart* part = io::ooxml::find_passthrough_part(wb, path);
  if (part == nullptr) {
    return unparseable("Slicer drawing part is missing");
  }
  return parse_drawing_part(part->bytes, drawing);
}

// Walks the table slicers of `sheet` in list order. In list mode (`all`) every slicer is appended; in lookup
// mode (`out`) the walk stops at the slicer with ordinal `want`, leaves it in `*out` and returns true.
Expected<bool, Error> scan(const Workbook& wb, std::size_t sheet, std::size_t want, Slot* out, std::vector<Slot>* all) {
  if (sheet >= wb.sheet_count()) {
    return sheet_index_out_of_range(sheet, wb.sheet_count());
  }
  pugi::xml_document drawing;
  bool drawing_loaded = false;
  std::unordered_map<std::string, pugi::xml_node> frames;
  CacheIndex caches(wb);
  std::size_t ordinal = 0;
  for (const UnknownRelationship& rel : wb.sheet(sheet).unknown_relationships()) {
    pugi::xml_document doc;
    if (rel.type != kRelSlicer || rel.target_external || !io::ooxml::load_part_dom(wb, rel.target, "slicer", doc)) {
      continue;
    }
    if (!drawing_loaded) {
      RETURN_IF_ERROR(load_drawing(wb, sheet, drawing));
      frames = frames_by_name(drawing);
      drawing_loaded = true;
    }
    for (const pugi::xml_node& node : children_local(doc.document_element(), "slicer")) {
      Slot slot;
      SlicerInfo& info = slot.info;
      info.cache_name = node.attribute("cache").value();
      const CacheIndex::Entry* cache_entry = caches.find(info.cache_name);
      if (cache_entry == nullptr) {
        continue;
      }
      const pugi::xml_document& cache = cache_entry->doc;
      slot.cache_part = cache_entry->path;
      slot.slicers_part = rel.target;
      info.name = node.attribute("name").value();
      info.caption = node.attribute("caption").value();
      info.style = node.attribute("style").value();
      info.column_count = io::parse_xml_u32_attr(node.attribute("columnCount"), 1);
      info.row_height = io::parse_xml_u32_attr(node.attribute("rowHeight"), 0);
      const pugi::xml_node table_cache = table_cache_of(cache);
      slot.table_id = io::parse_xml_u32_attr(table_cache.attribute("tableId"), 0);
      slot.column_id = io::parse_xml_u32_attr(table_cache.attribute("column"), 0);
      info.column_name = cache.document_element().attribute("sourceName").value();
      for (const TableMetadata& table : wb.tables()) {
        if (table.id != slot.table_id) {
          continue;
        }
        info.table_name = table.name;
        for (const TableColumn& column : table.columns) {
          if (column.id == slot.column_id) {
            info.column_name = column.name;
          }
        }
      }
      const std::string_view cross = table_cache.attribute("crossFilter").value();
      info.sort_order = std::string_view(table_cache.attribute("sortOrder").value()) == "descending"
                            ? SlicerSortOrder::kDescending
                            : SlicerSortOrder::kAscending;
      info.cross_filter = cross == "none"                  ? SlicerCrossFilter::kNone
                          : cross == "showItemsWithNoData" ? SlicerCrossFilter::kShowItemsWithNoData
                                                           : SlicerCrossFilter::kShowItemsWithDataAtTop;
      if (const auto frame = frames.find(info.name); frame != frames.end()) {
        info.object = read_drawing_object(frame->second, {});
      }
      if (all != nullptr) {
        all->push_back(std::move(slot));
      } else if (ordinal == want) {
        *out = std::move(slot);
        return true;
      }
      ++ordinal;
    }
  }
  return false;
}

// Loads slicer `index` of `sheet` into `slot`.
Expected<void, Error> slot_at(const Workbook& wb, std::size_t sheet, std::size_t index, Slot& slot) {
  ASSIGN_OR_RETURN(const bool found, scan(wb, sheet, index, &slot, nullptr));
  if (!found) {
    return make_error(FormulonErrorCode::kIndexOutOfRange, "index must be less than the slicer count");
  }
  return Expected<void, Error>::Ok();
}

// Loads the slicers part of `slot` into `doc` and returns the element of its slicer.
Expected<pugi::xml_node, Error> load_slicer_node(const Workbook& wb, const Slot& slot, pugi::xml_document& doc) {
  RETURN_IF_ERROR(io::ooxml::load_part_dom(wb, slot.slicers_part, "slicer", doc));
  for (const pugi::xml_node& node : children_local(doc.document_element(), "slicer")) {
    if (slot.info.name == node.attribute("name").value()) {
      return node;
    }
  }
  return invalid("Slicer element is missing");
}

// Sets `name` to `value`, or removes it when `value` is the schema default.
void put_attr_unless(pugi::xml_node node, const char* name, const std::string& value, std::string_view dflt) {
  if (value == dflt) {
    node.remove_attribute(name);
  } else {
    io::set_attr(node, name, value);
  }
}

void apply_slicer(pugi::xml_node node, const SlicerSpec& s) {
  using namespace slicer_field;
  if ((s.fields & kCaption) != 0U) {
    io::set_attr(node, "caption", s.caption);
  }
  if ((s.fields & kStyle) != 0U) {
    put_attr_unless(node, "style", s.style, "");
  }
  if ((s.fields & kColumnCount) != 0U) {
    put_attr_unless(node, "columnCount", std::to_string(s.column_count), "1");
  }
  if ((s.fields & kRowHeight) != 0U) {
    io::set_attr(node, "rowHeight", s.row_height);
  }
}

void apply_cache(pugi::xml_node table_cache, const SlicerSpec& s) {
  constexpr const char* kCrossNames[] = {"showItemsWithDataAtTop", "showItemsWithNoData", "none"};
  if ((s.fields & slicer_field::kSortOrder) != 0U) {
    put_attr_unless(table_cache, "sortOrder", s.sort_order == SlicerSortOrder::kDescending ? "descending" : "ascending",
                    "ascending");
  }
  if ((s.fields & slicer_field::kCrossFilter) != 0U) {
    put_attr_unless(table_cache, "crossFilter", kCrossNames[static_cast<std::size_t>(s.cross_filter)], kCrossNames[0]);
  }
}

// Moves a two-cell frame to the spec's markers and its fallback shape to the matching box.
void apply_anchor(const Workbook& wb, std::size_t sheet, pugi::xml_node anchor, const SlicerSpec& s) {
  write_anchor_point(child_local(anchor, "from"), s.from);
  write_anchor_point(child_local(anchor, "to"), s.to);
  const pugi::xml_node fallback = find_descendant(anchor, "Fallback");
  const pugi::xml_node off = find_descendant(fallback, "off");
  const pugi::xml_node ext = find_descendant(fallback, "ext");
  if (!off || !ext) {
    return;
  }
  const Geometry geo(wb, wb.sheet(sheet));
  const std::int64_t x = geo.point_offset(false, s.from);
  const std::int64_t y = geo.point_offset(true, s.from);
  io::set_attr(off, "x", x);
  io::set_attr(off, "y", y);
  io::set_attr(ext, "cx", geo.span(false, s.from, s.to));
  io::set_attr(ext, "cy", geo.span(true, s.from, s.to));
}

Expected<void, Error> check_spec(const SlicerSpec& s) {
  using namespace slicer_field;
  if ((s.fields & ~kAll) != 0U || strings::has_ascii_control(s.name) || strings::has_ascii_control(s.caption) ||
      strings::has_ascii_control(s.style) || ((s.fields & kName) != 0U && s.name.empty())) {
    return invalid("Slicer spec has an unknown field bit, an empty name or a control character in its text");
  }
  if ((s.fields & kColumnCount) != 0U && (s.column_count == 0U || s.column_count > kMaxColumnCount)) {
    return invalid("column_count must be in 1..20000");
  }
  if ((s.fields & kRowHeight) != 0U && (s.row_height <= 0 || s.row_height >= kEmuLimit)) {
    return invalid("row_height_pt must be positive and within the sheet");
  }
  if ((s.fields & kAnchor) != 0U &&
      (!anchor_point_in_range(s.from) || !anchor_point_in_range(s.to) || to_cell_precedes(s.from, s.to))) {
    return invalid("placement.anchor must lie within the sheet and its end cell must not precede its start cell");
  }
  return Expected<void, Error>::Ok();
}

// Appends `entry` to the list element of the extension `skeleton` describes, in the `<extLst>` text `xml`,
// copying the extension from `skeleton` when absent.
void add_ext_entry(std::string& xml, const char* skeleton, const std::string& entry) {
  pugi::xml_document doc;
  pugi::xml_document tmpl;
  doc.load_string(xml.empty() ? "<extLst/>" : xml.c_str());
  tmpl.load_string(skeleton);
  pugi::xml_node root = doc.document_element();
  const pugi::xml_node want = tmpl.document_element();
  pugi::xml_node ext;
  for (const pugi::xml_node& candidate : children_local(root, "ext")) {
    if (std::string_view(candidate.attribute("uri").value()) == want.attribute("uri").value()) {
      ext = candidate;
    }
  }
  if (!ext) {
    ext = root.append_copy(want);
  }
  pugi::xml_node list = child_local(ext, local_name(want.first_child()));
  if (!list) {
    list = ext.append_copy(want.first_child());
  }
  list.append_buffer(entry.data(), entry.size());
  xml = io::kept_xml(root, xml);
}

// Drops the element naming relationship `rid` from the `<extLst>` text `xml`, with the parents it empties.
void drop_ext_entry(std::string& xml, std::string_view rid) {
  pugi::xml_document doc;
  if (xml.empty() || !doc.load_string(xml.c_str())) {
    return;
  }
  pugi::xml_node root = doc.document_element();
  pugi::xml_node doomed =
      root.find_node([rid](const pugi::xml_node& node) { return rid == node.attribute("r:id").value(); });
  while (doomed && doomed.parent() != root) {
    pugi::xml_node parent = doomed.parent();
    parent.remove_child(doomed);
    if (io::has_element_child(parent)) {
      doomed = pugi::xml_node();
    } else {
      doomed = parent;
    }
    if (!doomed) {
      xml = io::kept_xml(root, xml);
      return;
    }
  }
  root.remove_child(doomed);
  io::store_root_xml(xml, doc);
}

// Removes the relationship to `path` from `rels` and returns its id.
std::string detach(std::vector<UnknownRelationship>& rels, std::string_view path) {
  std::string id;
  rels.erase(std::remove_if(rels.begin(), rels.end(),
                            [&](const UnknownRelationship& rel) {
                              const bool hit = rel.target == path;
                              if (hit) {
                                id = rel.id;
                              }
                              return hit;
                            }),
             rels.end());
  return id;
}

// Records a relationship of `type` to `path` in `rels` and its `<tag r:id>` entry in the `<extLst>` text `ext`.
void link_part(std::vector<UnknownRelationship>& rels, std::string& ext, std::string_view type, const std::string& path,
               const char* skeleton, const char* tag) {
  const std::string rid = next_unknown_rel_id(rels);
  rels.push_back({rid, std::string(type), path, false});
  add_ext_entry(ext, skeleton, std::string("<") + tag + " r:id=\"" + rid + "\"/>");
}

// True when a slicer part of any sheet still names cache `name`, or when memory ran out and none could be ruled out.
bool cache_in_use(const Workbook& wb, std::string_view name) {
  for (const PassthroughPart& part : wb.passthrough_parts()) {
    pugi::xml_document doc;
    if (strings::starts_with(part.path, "xl/slicers/") && io::ooxml::load_part_dom(wb, part.path, "slicer", doc) &&
        doc.find_node([name](const pugi::xml_node& node) {
          return is_element(node, "slicer") && name == node.attribute("cache").value();
        })) {
      return true;
    }
  }
  return !io::check_xml_memory();
}

// `base`, then `base<sep>1`, `base<sep>2`... until it collides with no name in `taken`
// (`sheet_names::write_collides`).
std::string unique_name(const std::string& base, const char* sep, const std::vector<std::string>& taken) {
  const auto used = [&taken](const std::string& name) {
    return sheet_names::write_collides(taken, name, sheet_names::kNotFound);
  };
  std::string name = base;
  for (std::uint32_t n = 1; used(name); ++n) {
    name = base + sep + std::to_string(n);
  }
  return name;
}

// `name` attributes of every element in the parts under `dir`.
void collect_names(const Workbook& wb, std::string_view dir, std::vector<std::string>& names) {
  for (const PassthroughPart& part : wb.passthrough_parts()) {
    pugi::xml_document doc;
    if (strings::starts_with(part.path, dir) && io::ooxml::load_part_dom(wb, part.path, "slicer", doc)) {
      doc.find_node([&names](const pugi::xml_node& node) {
        if (node.attribute("name")) {
          names.emplace_back(node.attribute("name").value());
        }
        return false;
      });
    }
  }
}

// Anchor of a new slicer's frame with its fallback shape; the id, names and markers are set after parsing.
constexpr const char* kFrameXml =
    "<xdr:twoCellAnchor editAs=\"oneCell\"><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row>"
    "<xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row>"
    "<xdr:rowOff>0</xdr:rowOff></xdr:to><mc:AlternateContent "
    "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\"><mc:Choice "
    "xmlns:sle15=\"http://schemas.microsoft.com/office/drawing/2012/slicer\" Requires=\"sle15\"><xdr:graphicFrame "
    "macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"0\" name=\"\"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>"
    "<xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm><a:graphic><a:graphicData "
    "uri=\"http://schemas.microsoft.com/office/drawing/2010/slicer\"><sle:slicer "
    "xmlns:sle=\"http://schemas.microsoft.com/office/drawing/2010/slicer\" "
    "name=\"\"/></a:graphicData></a:graphic></xdr:graphicFrame></mc:Choice><mc:Fallback><xdr:sp macro=\"\" "
    "textlink=\"\"><xdr:nvSpPr><xdr:cNvPr id=\"0\" name=\"\"/><xdr:cNvSpPr><a:spLocks "
    "noTextEdit=\"1\"/></xdr:cNvSpPr></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" "
    "cy=\"0\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:solidFill><a:prstClr "
    "val=\"white\"/></a:solidFill><a:ln w=\"1\"><a:solidFill><a:prstClr val=\"green\"/></a:solidFill></a:ln>"
    "</xdr:spPr><xdr:txBody><a:bodyPr vertOverflow=\"clip\" horzOverflow=\"clip\"/><a:lstStyle/><a:p><a:r><a:rPr "
    "lang=\"en-US\" sz=\"1100\"/><a:t>This shape represents a slicer. Slicers need an application that supports "
    "them.</a:t></a:r></a:p></xdr:txBody></xdr:sp></mc:Fallback></mc:AlternateContent><xdr:clientData/>"
    "</xdr:twoCellAnchor>";

}  // namespace

Expected<std::vector<SlicerInfo>, Error> list_slicers(const Workbook& wb, std::size_t sheet) {
  std::vector<Slot> slots;
  RETURN_IF_ERROR(scan(wb, sheet, 0, nullptr, &slots));
  std::vector<SlicerInfo> infos;
  infos.reserve(slots.size());
  for (Slot& slot : slots) {
    infos.push_back(std::move(slot.info));
  }
  return infos;
}

Expected<SlicerAddCheck, Error> check_add_slicer(const Workbook& wb, std::size_t sheet, std::size_t table_index,
                                                 std::size_t column, const SlicerSpec& spec) {
  RETURN_IF_ERROR(check_spec(spec));
  if (sheet >= wb.sheet_count()) {
    return sheet_index_out_of_range(sheet, wb.sheet_count());
  }
  if (wb.sheet(sheet).is_opaque_ooxml_sheet() || table_index >= wb.tables().size() ||
      (spec.fields & slicer_field::kAnchor) == 0U) {
    return invalid("sheet_index is not a worksheet, table_index is out of range, or placement.anchor is missing");
  }
  if (column >= wb.tables()[table_index].columns.size()) {
    return make_error(FormulonErrorCode::kIndexOutOfRange, "column_index must be less than the table column count");
  }
  const std::vector<UnknownRelationship>& sheet_rels = wb.sheet(sheet).unknown_relationships();
  if (std::any_of(sheet_rels.begin(), sheet_rels.end(),
                  [](const UnknownRelationship& rel) { return rel.type == io::kRelDrawing; })) {
    return unparseable("Drawing retained from an xlsb package is not editable");
  }
  const TableColumn& col = wb.tables()[table_index].columns[column];
  std::vector<std::string> slicer_names;
  std::vector<std::string> cache_names;
  collect_names(wb, "xl/slicers/", slicer_names);
  collect_names(wb, "xl/slicerCaches/", cache_names);
  for (const DefinedName& defined : wb.defined_names()) {
    cache_names.push_back(defined.name);
  }
  const std::string name =
      unique_name((spec.fields & slicer_field::kName) != 0U ? spec.name : col.name, " ", slicer_names);
  std::string cache_base = "Slicer_";
  for (const char c : col.name) {
    const auto byte = static_cast<unsigned char>(c);
    cache_base.push_back(
        strings::is_ascii_alpha(c) || strings::is_ascii_digit(c) || c == '_' || c == '.' || byte >= 0x80U ? c : '_');
  }
  const std::string cache_name = unique_name(cache_base, "", cache_names);
  if (!is_valid_defined_name(cache_name)) {
    return invalid("The column name yields no valid cache name");
  }
  return SlicerAddCheck{name, cache_name};
}

Expected<std::uint32_t, Error> add_slicer(Workbook& wb, std::size_t sheet, std::size_t table_index, std::size_t column,
                                          const SlicerSpec& request) {
  using namespace slicer_field;
  ASSIGN_OR_RETURN(SlicerAddCheck checked, check_add_slicer(wb, sheet, table_index, column, request));
  SlicerSpec spec = request;
  const TableMetadata& table = wb.tables()[table_index];
  const TableColumn& col = table.columns[column];
  const std::string& name = checked.name;
  const std::string& cache_name = checked.cache_name;
  if ((spec.fields & kCaption) == 0U) {
    spec.caption = col.name;
  }
  if ((spec.fields & kRowHeight) == 0U) {
    spec.row_height = kDefaultRowHeight;
  }
  spec.fields |= kCaption | kRowHeight;

  pugi::xml_document drawing;
  std::string drawing_path = wb.sheet(sheet).drawing_rel_target();
  const bool fresh_drawing = drawing_path.empty();
  if (fresh_drawing) {
    drawing_path = drawing_edit::unused_part_path(wb, "xl/drawings/drawing", "xml");
    drawing.load_string(kDrawingRoot);
  } else {
    RETURN_IF_ERROR(load_drawing(wb, sheet, drawing));
  }
  ASSIGN_OR_RETURN(const std::uint32_t frame_id, drawing_edit::allocate_drawing_id(wb.sheet(sheet), drawing));
  pugi::xml_node drawing_root = drawing.document_element();
  // The frame is spelled with the prefixes the drawing binds, declared on its root when unbound.
  const std::string frame_xml =
      drawing::respell_elements(drawing::respell_elements(kFrameXml, "xdr", drawing::xdr_prefix(drawing_root)), "a",
                                drawing::a_prefix(drawing_root));
  if (!drawing_root.append_buffer(frame_xml.data(), frame_xml.size())) {
    return invalid("Frame could not be built");
  }
  const pugi::xml_node frame = drawing_root.last_child();
  const pugi::xml_node cnvpr = find_descendant(frame, "cNvPr");
  io::set_attr(cnvpr, "id", frame_id);
  io::set_attr(cnvpr, "name", name);
  // The fallback shape carries the frame's id and name, as Excel writes them.
  const pugi::xml_node fallback_cnvpr = find_descendant(find_descendant(frame, "Fallback"), "cNvPr");
  io::set_attr(fallback_cnvpr, "id", frame_id);
  io::set_attr(fallback_cnvpr, "name", name);
  io::set_attr(find_descendant(frame, "slicer"), "name", name);
  apply_anchor(wb, sheet, frame, spec);

  std::string slicers_path;
  const std::vector<UnknownRelationship>& sheet_rels = wb.sheet(sheet).unknown_relationships();
  for (const UnknownRelationship& rel : sheet_rels) {
    if (rel.type == kRelSlicer && !rel.target_external && io::ooxml::find_passthrough_part(wb, rel.target) != nullptr) {
      slicers_path = rel.target;
      break;
    }
  }
  const bool fresh_slicers = slicers_path.empty();
  pugi::xml_document slicers;
  if (fresh_slicers) {
    slicers_path = drawing_edit::unused_part_path(wb, "xl/slicers/slicer", "xml");
    slicers.load_string(kSlicersRoot);
  } else {
    RETURN_IF_ERROR(io::ooxml::load_part_dom(wb, slicers_path, "slicer", slicers));
  }
  const std::string prefix(io::qname_prefix_colon(slicers.document_element().name()));
  pugi::xml_node node = slicers.document_element().append_child((prefix + "slicer").c_str());
  io::set_attr(node, "name", name);
  io::set_attr(node, "cache", cache_name);
  apply_slicer(node, spec);

  pugi::xml_document cache;
  cache.load_string(kCacheRoot);
  io::set_attr(cache.document_element(), "name", cache_name);
  io::set_attr(cache.document_element(), "sourceName", col.name);
  const pugi::xml_node table_cache = table_cache_of(cache);
  io::set_attr(table_cache, "tableId", table.id);
  io::set_attr(table_cache, "column", col.id);
  apply_cache(table_cache, spec);

  const std::string cache_path = drawing_edit::unused_part_path(wb, "xl/slicerCaches/slicerCache", "xml");
  std::vector<UnknownRelationship> new_sheet_rels = sheet_rels;
  std::string sheet_ext = wb.sheet(sheet).ext_lst_xml();
  if (fresh_slicers) {
    link_part(new_sheet_rels, sheet_ext, kRelSlicer, slicers_path, kSheetExt, "x14:slicer");
  }
  std::vector<UnknownRelationship> book_rels = wb.unknown_workbook_rels();
  std::string book_ext = wb.workbook_ext_lst_xml();
  link_part(book_rels, book_ext, kRelCache, cache_path, kBookExt, "x14:slicerCache");
  // Asked before a part is stored: an entry that could not be built would leave its relationship unnamed.
  RETURN_IF_ERROR(io::check_xml_memory());
  RETURN_IF_ERROR(drawing_edit::write_part_dom(wb, cache_path, "application/vnd.ms-excel.slicerCache+xml", cache));
  RETURN_IF_ERROR(drawing_edit::write_part_dom(wb, slicers_path, "application/vnd.ms-excel.slicer+xml", slicers));
  RETURN_IF_ERROR(drawing_edit::write_part_dom(wb, drawing_path, chart_ns::kCtDrawing, drawing));
  if (fresh_drawing) {
    wb.sheet(sheet).set_drawing_rel_target(drawing_path);
  }
  if (fresh_slicers) {
    wb.sheet(sheet).set_unknown_relationships(std::move(new_sheet_rels));
    wb.sheet(sheet).set_ext_lst_xml(std::move(sheet_ext));
  }
  wb.set_unknown_workbook_rels(std::move(book_rels));
  wb.set_workbook_ext_lst_xml(std::move(book_ext));
  RETURN_IF_ERROR(wb.set_defined_name(cache_name, "#N/A"));
  return frame_id;
}

namespace {

// Every check `update_slicer` makes before it writes; fills `slot`, `drawing` and `frame` for the write.
Expected<void, Error> check_update(const Workbook& wb, std::size_t sheet, std::size_t index, const SlicerSpec& spec,
                                   Slot& slot, pugi::xml_document& drawing, pugi::xml_node& frame) {
  using namespace slicer_field;
  RETURN_IF_ERROR(check_spec(spec));
  RETURN_IF_ERROR(slot_at(wb, sheet, index, slot));
  if ((spec.fields & kName) != 0U) {
    return invalid("name cannot be changed on a slicer");
  }
  RETURN_IF_ERROR(load_drawing(wb, sheet, drawing));
  frame = find_frame(drawing, slot.info.name);
  if ((spec.fields & kAnchor) != 0U && (!frame || !is_element(frame, "twoCellAnchor"))) {
    return invalid("placement.anchor needs a slicer with a two-cell frame");
  }
  return Expected<void, Error>::Ok();
}

}  // namespace

Expected<void, Error> update_slicer(Workbook& wb, std::size_t sheet, std::size_t index, const SlicerSpec& spec) {
  using namespace slicer_field;
  Slot slot;
  pugi::xml_document drawing;
  pugi::xml_node frame;
  RETURN_IF_ERROR(check_update(wb, sheet, index, spec, slot, drawing, frame));
  if ((spec.fields & (kCaption | kStyle | kColumnCount | kRowHeight)) != 0U) {
    pugi::xml_document doc;
    ASSIGN_OR_RETURN(pugi::xml_node node, load_slicer_node(wb, slot, doc));
    apply_slicer(node, spec);
    RETURN_IF_ERROR(io::ooxml::store_part_dom(wb, slot.slicers_part, doc));
  }
  if ((spec.fields & (kSortOrder | kCrossFilter)) != 0U) {
    pugi::xml_document doc;
    RETURN_IF_ERROR(io::ooxml::load_part_dom(wb, slot.cache_part, "slicer", doc));
    apply_cache(table_cache_of(doc), spec);
    RETURN_IF_ERROR(io::ooxml::store_part_dom(wb, slot.cache_part, doc));
  }
  if ((spec.fields & kAnchor) != 0U) {
    apply_anchor(wb, sheet, frame, spec);
    RETURN_IF_ERROR(io::ooxml::store_part_dom(wb, wb.sheet(sheet).drawing_rel_target(), drawing));
  }
  return Expected<void, Error>::Ok();
}

Expected<void, Error> update_slicer(Workbook& wb, std::size_t sheet, std::uint32_t object_id,
                                    const DrawingCommonPatch* common, const SlicerSpec* slicer) {
  ASSIGN_OR_RETURN(std::vector<SlicerInfo> slicers, list_slicers(wb, sheet));
  std::size_t index = slicers.size();
  for (std::size_t i = 0; i < slicers.size(); ++i) {
    if (slicers[i].object.object_id == object_id && object_id != 0U) {
      index = i;
      break;
    }
  }
  if (index == slicers.size()) {
    return make_error(FormulonErrorCode::kNotFound, "object_id does not name a slicer");
  }
  if (slicer != nullptr) {
    Slot slot;
    pugi::xml_document drawing;
    pugi::xml_node frame;
    RETURN_IF_ERROR(check_update(wb, sheet, index, *slicer, slot, drawing, frame));
  }
  // The common half checks itself before it writes; the slicer half, checked above, then only writes.
  if (common != nullptr) {
    RETURN_IF_ERROR(update_drawing(wb, sheet, object_id, *common));
  }
  if (slicer != nullptr) {
    RETURN_IF_ERROR(update_slicer(wb, sheet, index, *slicer));
  }
  return Expected<void, Error>::Ok();
}

namespace {

// Removes the part at `path` together with the relationship and extension entry that reach it, from the sheet
// (`sheet` given) or the workbook, and then the part itself. All three stay, and
// false returns, when the entry could not be taken out.
bool drop_linked_part(Workbook& wb, const std::size_t* sheet, const std::string& path) {
  std::vector<UnknownRelationship> rels =
      sheet != nullptr ? wb.sheet(*sheet).unknown_relationships() : wb.unknown_workbook_rels();
  std::string ext = sheet != nullptr ? wb.sheet(*sheet).ext_lst_xml() : wb.workbook_ext_lst_xml();
  drop_ext_entry(ext, detach(rels, path));
  if (!io::check_xml_memory()) {
    return false;
  }
  if (sheet != nullptr) {
    wb.sheet(*sheet).set_unknown_relationships(std::move(rels));
    wb.sheet(*sheet).set_ext_lst_xml(std::move(ext));
  } else {
    wb.set_unknown_workbook_rels(std::move(rels));
    wb.set_workbook_ext_lst_xml(std::move(ext));
  }
  io::ooxml::remove_orphans(wb, {path});
  return true;
}

// Loads what removing the slicer of `slot` reads: the drawing, the slicers part and the slicer's element.
Expected<void, Error> prepare_remove_slot(const Workbook& wb, std::size_t sheet, const Slot& slot,
                                          pugi::xml_document& drawing, pugi::xml_document& doc, pugi::xml_node& node) {
  RETURN_IF_ERROR(load_drawing(wb, sheet, drawing));
  ASSIGN_OR_RETURN(node, load_slicer_node(wb, slot, doc));
  if (find_frame(drawing, slot.info.name)) {
    RETURN_IF_ERROR(load_part_rels(wb, wb.sheet(sheet).drawing_rel_target()));
  }
  return Expected<void, Error>::Ok();
}

// Removes the slicer of `slot`; the `Slicer_*` names of caches that went with it are appended to `dropped`.
Expected<void, Error> remove_slot(Workbook& wb, std::size_t sheet, const Slot& slot,
                                  std::vector<std::string>& dropped) {
  pugi::xml_document drawing;
  pugi::xml_document doc;
  pugi::xml_node node;
  RETURN_IF_ERROR(prepare_remove_slot(wb, sheet, slot, drawing, doc, node));
  if (const pugi::xml_node frame = find_frame(drawing, slot.info.name)) {
    const pugi::xml_node top = drawing_edit::top_of(drawing.document_element(), frame);
    RETURN_IF_ERROR(drawing_edit::drop_objects(wb, sheet, wb.sheet(sheet).drawing_rel_target(), drawing, {top}));
  }
  doc.document_element().remove_child(node);
  if (children_local(doc.document_element(), "slicer").empty()) {
    drop_linked_part(wb, &sheet, slot.slicers_part);
  } else {
    RETURN_IF_ERROR(io::ooxml::store_part_dom(wb, slot.slicers_part, doc));
  }
  if (!cache_in_use(wb, slot.info.cache_name) && drop_linked_part(wb, nullptr, slot.cache_part)) {
    dropped.push_back(slot.info.cache_name);
  }
  return Expected<void, Error>::Ok();
}

// Removes slicer `index` as `remove_slot` does.
Expected<void, Error> remove_slicer_at(Workbook& wb, std::size_t sheet, std::size_t index,
                                       std::vector<std::string>& dropped) {
  Slot slot;
  RETURN_IF_ERROR(slot_at(wb, sheet, index, slot));
  return remove_slot(wb, sheet, slot, dropped);
}

// Renames the pivot table `name` of `sheet` in every slicer and timeline cache connected to it, or takes it out of the
// slicer caches when `new_name` is null.
void edit_connected_pivot(Workbook& wb, std::size_t sheet, std::string_view name, const std::string* new_name) {
  const std::uint32_t sheet_id = wb.sheet(sheet).source_sheet_id();
  for (const UnknownRelationship& rel : wb.unknown_workbook_rels()) {
    pugi::xml_document doc;
    if ((rel.type != kRelCache && (new_name == nullptr || rel.type != kRelTimelineCache)) || rel.target_external ||
        !io::ooxml::load_part_dom(wb, rel.target, "slicer", doc)) {
      continue;
    }
    pugi::xml_node connected = child_local(doc.document_element(), "pivotTables");
    bool changed = false;
    for (const pugi::xml_node& table : children_local(connected, "pivotTable")) {
      if (io::parse_xml_u32_attr(table.attribute("tabId"), 0) != sheet_id || name != table.attribute("name").value()) {
        continue;
      }
      if (new_name != nullptr) {
        io::set_attr(table, "name", *new_name);
      } else {
        connected.remove_child(table);
      }
      changed = true;
    }
    if (!changed) {
      continue;
    }
    if (!io::has_element_child(connected)) {
      doc.document_element().remove_child(connected);
    }
    static_cast<void>(io::ooxml::store_part_dom(wb, rel.target, doc));
  }
}

// A slicer cache of the workbook, over a table or a pivot cache.
struct CachePart {
  std::string name;
  std::string path;
};

// The loadable slicer caches whose part `wanted` accepts, in relationship order.
std::vector<CachePart> caches_where(const Workbook& wb, FunctionRef<bool(const pugi::xml_document&)> wanted) {
  std::vector<CachePart> caches;
  for (const UnknownRelationship& rel : wb.unknown_workbook_rels()) {
    pugi::xml_document doc;
    if (rel.type == kRelCache && !rel.target_external && io::ooxml::load_part_dom(wb, rel.target, "slicer", doc) &&
        wanted(doc)) {
      caches.push_back({doc.document_element().attribute("name").value(), rel.target});
    }
  }
  return caches;
}

// The slicers of `sheet` that use one of `caches`, in list order, with their names and parts only.
std::vector<Slot> cache_slots(const Workbook& wb, std::size_t sheet, const std::vector<CachePart>& caches) {
  std::vector<Slot> slots;
  for (const UnknownRelationship& rel : wb.sheet(sheet).unknown_relationships()) {
    pugi::xml_document doc;
    if (rel.type != kRelSlicer || rel.target_external || !io::ooxml::load_part_dom(wb, rel.target, "slicer", doc)) {
      continue;
    }
    for (const pugi::xml_node& node : children_local(doc.document_element(), "slicer")) {
      for (const CachePart& cache : caches) {
        if (cache.name == node.attribute("cache").value()) {
          Slot slot;
          slot.info.name = node.attribute("name").value();
          slot.info.cache_name = cache.name;
          slot.slicers_part = rel.target;
          slot.cache_part = cache.path;
          slots.push_back(std::move(slot));
          break;
        }
      }
    }
  }
  return slots;
}

// The slicers of `sheet` over a table or a pivot cache, as `cache_slots` gives them.
std::vector<Slot> every_slot(const Workbook& wb, std::size_t sheet) {
  const std::vector<UnknownRelationship>& rels = wb.sheet(sheet).unknown_relationships();
  if (std::none_of(rels.begin(), rels.end(), [](const UnknownRelationship& rel) { return rel.type == kRelSlicer; })) {
    return {};
  }
  const auto any = [](const pugi::xml_document&) { return true; };
  return cache_slots(wb, sheet, caches_where(wb, any));
}

// Removes `slots` of `sheet`, each cache with its last slicer.
void remove_slots(Workbook& wb, std::size_t sheet, const std::vector<Slot>& slots, std::vector<std::string>& dropped) {
  for (const Slot& slot : slots) {
    static_cast<void>(remove_slot(wb, sheet, slot, dropped));
  }
}

// Removes `caches` with every slicer using them and their `Slicer_*` defined names.
void remove_caches(Workbook& wb, const std::vector<CachePart>& caches) {
  if (caches.empty()) {
    return;
  }
  std::vector<std::string> dropped;
  for (std::size_t sheet = 0; sheet < wb.sheet_count(); ++sheet) {
    remove_slots(wb, sheet, cache_slots(wb, sheet, caches), dropped);
  }
  for (const CachePart& cache : caches) {
    // A cache no slicer uses has not gone with one.
    if (std::find(dropped.begin(), dropped.end(), cache.name) == dropped.end() && !cache_in_use(wb, cache.name) &&
        drop_linked_part(wb, nullptr, cache.path)) {
      dropped.push_back(cache.name);
    }
  }
  for (const std::string& name : dropped) {
    static_cast<void>(wb.set_defined_name(name, ""));
  }
}

// Whether `columns`, null for every column of the table, holds `id`.
bool names_column(const std::vector<std::uint32_t>* columns, std::uint32_t id) {
  return columns == nullptr || std::find(columns->begin(), columns->end(), id) != columns->end();
}

// Removes the slicers of `sheet` on the table `table_id`, only those on `columns` when given.
void remove_table_slots(Workbook& wb, std::size_t sheet, std::uint32_t table_id,
                        const std::vector<std::uint32_t>* columns, std::vector<std::string>& dropped) {
  std::vector<Slot> slots;
  if (!scan(wb, sheet, 0, nullptr, &slots)) {
    return;
  }
  slots.erase(std::remove_if(slots.begin(), slots.end(),
                             [&](const Slot& slot) {
                               return slot.table_id != table_id || !names_column(columns, slot.column_id);
                             }),
              slots.end());
  remove_slots(wb, sheet, slots, dropped);
}

void remove_table_slicers_at(Workbook& wb, std::uint32_t table_id, const std::vector<std::uint32_t>* columns,
                             std::vector<std::string>& dropped) {
  for (std::size_t sheet = 0; sheet < wb.sheet_count(); ++sheet) {
    remove_table_slots(wb, sheet, table_id, columns, dropped);
  }
  for (const UnknownRelationship& rel : std::vector<UnknownRelationship>(wb.unknown_workbook_rels())) {
    pugi::xml_document doc;
    if (rel.type == kRelCache && io::ooxml::load_part_dom(wb, rel.target, "slicer", doc) &&
        io::parse_xml_u32_attr(table_cache_of(doc).attribute("tableId"), 0) == table_id &&
        names_column(columns, io::parse_xml_u32_attr(table_cache_of(doc).attribute("column"), 0))) {
      const std::string name = doc.document_element().attribute("name").value();
      if (!cache_in_use(wb, name) && drop_linked_part(wb, nullptr, rel.target)) {
        dropped.push_back(name);
      }
    }
  }
}

}  // namespace

Expected<void, Error> check_remove_slicer_at(const Workbook& wb, std::size_t sheet, std::size_t index) {
  Slot slot;
  pugi::xml_document drawing;
  pugi::xml_document doc;
  pugi::xml_node node;
  RETURN_IF_ERROR(slot_at(wb, sheet, index, slot));
  return prepare_remove_slot(wb, sheet, slot, drawing, doc, node);
}

Expected<void, Error> remove_slicer(Workbook& wb, std::size_t sheet, std::size_t index) {
  std::vector<std::string> dropped;
  RETURN_IF_ERROR(remove_slicer_at(wb, sheet, index, dropped));
  for (const std::string& name : dropped) {
    static_cast<void>(wb.set_defined_name(name, ""));
  }
  return Expected<void, Error>::Ok();
}

void remove_table_slicers(Workbook& wb, std::uint32_t table_id) {
  for (const std::string& name : remove_table_slicers_locked(wb, table_id)) {
    static_cast<void>(wb.set_defined_name(name, ""));
  }
}

std::vector<std::string> remove_table_slicers_locked(Workbook& wb, std::uint32_t table_id) {
  std::vector<std::string> dropped;
  remove_table_slicers_at(wb, table_id, nullptr, dropped);
  return dropped;
}

std::vector<std::string> remove_column_slicers_locked(Workbook& wb, std::uint32_t table_id,
                                                      const std::vector<std::uint32_t>& column_ids) {
  std::vector<std::string> dropped;
  if (!column_ids.empty()) {
    remove_table_slicers_at(wb, table_id, &column_ids, dropped);
  }
  return dropped;
}

void disconnect_pivot_from_slicers(Workbook& wb, std::size_t sheet, std::string_view name) {
  edit_connected_pivot(wb, sheet, name, nullptr);
}

void rename_pivot_in_slicers(Workbook& wb, std::size_t sheet, std::string_view old_name, const std::string& new_name) {
  edit_connected_pivot(wb, sheet, old_name, &new_name);
}

std::vector<std::string> remove_sheet_slicers(Workbook& wb, std::size_t sheet) {
  std::vector<std::string> dropped;
  for (const TableMetadata& table : wb.tables()) {
    if (table.sheet_index == sheet) {
      remove_table_slicers_at(wb, table.id, nullptr, dropped);
    }
  }
  remove_slots(wb, sheet, every_slot(wb, sheet), dropped);
  for (const std::unique_ptr<pivot::PivotTable>& table : wb.sheet(sheet).pivot_tables()) {
    if (table != nullptr) {
      disconnect_pivot_from_slicers(wb, sheet, table->name());
    }
  }
  return dropped;
}

void remove_pivot_cache_slicers(Workbook& wb, const pivot::PivotCache& cache) {
  if (const std::optional<std::uint32_t> id = slicer_id_of(cache)) {
    const auto over_cache = [&id](const pugi::xml_document& doc) { return is_over_pivot_cache(doc, *id); };
    remove_caches(wb, caches_where(wb, over_cache));
  }
}

void remove_lost_field_slicers(Workbook& wb, const pivot::PivotCache& cache,
                               const std::vector<std::string>& old_fields) {
  const std::optional<std::uint32_t> id = slicer_id_of(cache);
  if (!id.has_value()) {
    return;
  }
  const auto over_lost_field = [&](const pugi::xml_document& doc) {
    const std::string_view source = doc.document_element().attribute("sourceName").value();
    // The identity a refresh matches headers by.
    const auto is_source = [source](std::string_view name) {
      return name == source || sheet_names::wide_equal(name, source);
    };
    return is_over_pivot_cache(doc, *id) && std::any_of(old_fields.begin(), old_fields.end(), is_source) &&
           std::none_of(cache.fields().begin(), cache.fields().end(),
                        [&](const pivot::PivotCacheField& field) { return is_source(field.name); });
  };
  remove_caches(wb, caches_where(wb, over_lost_field));
}

std::vector<std::string> framed_slicers(const Workbook& wb, std::size_t sheet) {
  std::vector<std::string> names;
  const std::vector<Slot> slots = every_slot(wb, sheet);
  pugi::xml_document drawing;
  if (slots.empty() || !load_drawing(wb, sheet, drawing)) {
    return names;
  }
  for (const Slot& slot : slots) {
    if (find_frame(drawing, slot.info.name)) {
      names.push_back(slot.info.name);
    }
  }
  return names;
}

std::vector<std::string> remove_unframed_slicers(Workbook& wb, std::size_t sheet,
                                                 const std::vector<std::string>& framed) {
  std::vector<std::string> dropped;
  if (framed.empty()) {
    return dropped;
  }
  const std::vector<std::string> left = framed_slicers(wb, sheet);
  std::vector<Slot> slots = every_slot(wb, sheet);
  const auto holds = [](const std::vector<std::string>& names, const std::string& name) {
    return std::find(names.begin(), names.end(), name) != names.end();
  };
  slots.erase(
      std::remove_if(slots.begin(), slots.end(),
                     [&](const Slot& slot) { return !holds(framed, slot.info.name) || holds(left, slot.info.name); }),
      slots.end());
  remove_slots(wb, sheet, slots, dropped);
  return dropped;
}

}  // namespace formulon
