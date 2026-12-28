#ifndef FORMULON_DRAWING_DRAWING_EDIT_INTERNAL_H_
#define FORMULON_DRAWING_DRAWING_EDIT_INTERNAL_H_

// Drawing-part editing primitives, defined in `drawing_edit_internal.cpp` and shared by the drawing, shape,
// connector, slicer, snapshot, cell-picture and theme-package editors.

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <vector>

#include "drawing/drawing_edit.h"
#include "drawing/drawing_xml.h"
#include "drawing/slicer_edit.h"
#include "io/ooxml/part_graph.h"
#include "io/xml_utils.h"
#include "io/zip_reader.h"
#include "pugixml.hpp"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/resource_budget.h"
#include "utils/xsd_bool.h"

namespace formulon {

class Sheet;
class Workbook;

namespace drawing_edit {

inline Error invalid(const char* message) {
  return make_error(FormulonErrorCode::kInvalidArgument, message);
}

/// One past the largest EMU offset or extent a drawing anchor stores.
inline constexpr std::int64_t kEmuLimit = std::int64_t{1} << 31;

inline bool in_emu_range(std::int64_t value) {
  return value >= 0 && value < kEmuLimit;
}

/// Whether the marker's cell lies in the grid and both its offsets are in EMU range.
bool anchor_point_in_range(const AnchorPoint& p);

/// `kSecurityResourceLimit` when a package of `part_count` parts holding `total_bytes` would exceed what the
/// reader accepts on load, named by the reader's own part.
inline Expected<void, Error> check_package_limits(std::size_t part_count, std::size_t total_bytes) {
  if (part_count > io::kMaxParts) {
    return make_error(FormulonErrorCode::kSecurityResourceLimit,
                      "The package would hold more parts than the reader accepts",
                      limit_context("zip_parts", part_count, io::kMaxParts));
  }
  if (total_bytes > io::kMaxTotalExtractedBytes) {
    return make_error(FormulonErrorCode::kSecurityResourceLimit, "The package would exceed the reader's size limit",
                      limit_context("zip_total_bytes", total_bytes, io::kMaxTotalExtractedBytes));
  }
  return {};
}

/// `check_package_limits` for the workbook's passthrough parts plus `extra_parts` parts of `extra_bytes` bytes.
Expected<void, Error> check_package_growth(const Workbook& wb, std::size_t extra_parts, std::size_t extra_bytes);

inline Error not_found(const char* message) {
  return make_error(FormulonErrorCode::kNotFound, message);
}

inline Error unparseable(const char* message, std::string_view detail) {
  return make_error(FormulonErrorCode::kIoDrawingUnparseable, message, std::string(detail));
}

/// Visitor of `for_each_element` and `for_each_cnvpr`; `ctx` is the pointer handed to them.
using ElementVisit = void (*)(void* ctx, const pugi::xml_node& element);

// Calls `visit` on every element below `node`, in document order.
void for_each_element(const pugi::xml_node& node, ElementVisit visit, void* ctx);

// Calls `visit` on every `cNvPr` element below `node`, in document order.
void for_each_cnvpr(const pugi::xml_node& node, ElementVisit visit, void* ctx);

template <typename Fn>
void call_element_visit(void* ctx, const pugi::xml_node& element) {
  (*static_cast<const Fn*>(ctx))(element);
}

template <typename Fn>
void for_each_element(const pugi::xml_node& node, const Fn& fn) {
  for_each_element(node, &call_element_visit<Fn>, const_cast<void*>(static_cast<const void*>(&fn)));
}

template <typename Fn>
void for_each_cnvpr(const pugi::xml_node& node, const Fn& fn) {
  for_each_cnvpr(node, &call_element_visit<Fn>, const_cast<void*>(static_cast<const void*>(&fn)));
}

inline constexpr const char* kNoObject = "object_id does not name a picture or chart";
inline constexpr const char* kNotAbsolute = "anchor.kind may be absolute only on an object whose anchor is absolute";
inline constexpr const char* kAbsoluteCells = "anchor.from_row and anchor.from_col must be 0 on an absolute anchor";
inline constexpr const char* kAnchorOutOfRange = "anchor offsets, size and cells must be in range";
inline constexpr const char* kAnchorOutsideSheet = "anchor must lie within the sheet";
inline constexpr const char* kAnchorBoxOutsideSheet =
    "anchor.width_emu and anchor.height_emu must keep the object within the sheet";
inline constexpr const char* kZeroAnchorSize = "anchor.width_emu and anchor.height_emu must be non-zero";
inline constexpr const char* kToBeforeFrom =
    "anchor.to_row and anchor.to_col must not precede anchor.from_row and anchor.from_col";
inline constexpr const char* kNoShapeOrObject = "object_id does not name a picture, chart or shape";
inline constexpr const char* kNoSnapshotObject = "object_id does not name a picture, chart, shape, connector or group";
inline constexpr const char* kNoOrderable =
    "object_id does not name a picture, chart, shape, connector, group or slicer";

/// Object filter admitting every kind.
inline bool any_kind(DrawingObjectKind) {
  return true;
}

/// The `val <int32>` prefix of a guide formula.
inline constexpr std::string_view kGuideValuePrefix = "val ";

// The refusal of `object_id` by an edit whose kinds exclude it:
// `kInvalidArgument` when an object of another kind holds the id under `root`,
// `kNotFound` when none does.
Error refuse_object(const pugi::xml_node& root, std::uint32_t object_id, const char* message);

// Loads sheet `sheet`'s editable drawing into `doc` and returns its path; a
// sheet with no drawing holds no object (`kNotFound` with `missing`).
Expected<std::string, Error> load_object_drawing(const Workbook& wb, std::size_t sheet, pugi::xml_document& doc,
                                                 const char* missing = kNoObject);

// The id for a new object on `sheet`: the first id not used by a `cNvPr` in
// `doc` at or above the sheet's drawing counter, which then moves past it.
// `kPreconditionFailed` once the id space is exhausted.
Expected<std::uint32_t, Error> allocate_drawing_id(Sheet& sheet, const pugi::xml_document& doc);

// "<word> <id - 1>" with the workbook locale's word for `kind` (chart or
// picture); empty for any other kind.
std::string default_drawing_name(const Workbook& wb, DrawingObjectKind kind, std::uint32_t id);

// Whether `name` is "<word> <digits>" with `kind`'s word in the workbook's
// locale or in English.
bool is_default_drawing_name(const Workbook& wb, DrawingObjectKind kind, std::string_view name);

// Whether an attribute named `name` can hold a relationship id: prefixed, and not a namespace declaration.
bool is_rel_attr(std::string_view name);

// Values of the prefixed, non-`xmlns:` attributes of `node` and its subtree:
// the relationship ids it may name.
std::vector<std::string> relationship_refs(const pugi::xml_node& node);

// First `<stem><N>.<suffix>` with no part, and no path in `reserved`, named
// `<stem><N>.*`.
std::string unused_part_path(const Workbook& wb, const std::string& stem, const char* suffix,
                             const std::vector<std::string>& reserved = {});

Expected<void, Error> prepare_drawing(const Workbook& wb, std::string& path, pugi::xml_document& doc);

// Removes the top-level drawing elements `tops` from sheet `sheet`'s drawing
// part `path`, then the relationships no remaining element names and the parts
// they leave unreferenced. Excel drops a drawing part left empty, with the
// sheet's link to it.
Expected<void, Error> drop_objects(Workbook& wb, std::size_t sheet, const std::string& path, pugi::xml_document& doc,
                                   const std::vector<pugi::xml_node>& tops);

// Creates an empty part at `path` so `store_part_dom` can fill it.
Expected<void, Error> add_empty_part(Workbook& wb, const std::string& path, const char* content_type);

// Creates the part at `path` when absent and stores `doc` in it.
Expected<void, Error> write_part_dom(Workbook& wb, const std::string& path, const char* content_type,
                                     const pugi::xml_document& doc);

// The bytes of the part at `path`, empty when there is none; the state a failed edit restores.
std::vector<std::uint8_t> part_bytes(const Workbook& wb, const std::string& path);

void ensure_default_content_type(Workbook& wb, const char* extension, const char* content_type);

// The `xdr:wsDr` child holding `node`.
pugi::xml_node top_of(const pugi::xml_node& root, pugi::xml_node node);

// The `rot`, `flipH` and `flipV` attributes of an `a:xfrm`; absent reads as 0 / false.
struct XfrmTransform {
  std::int32_t rot = 0;  ///< 60000ths of a degree.
  bool flip_h = false;
  bool flip_v = false;
  bool operator==(const XfrmTransform& o) const { return rot == o.rot && flip_h == o.flip_h && flip_v == o.flip_v; }
  bool operator!=(const XfrmTransform& o) const { return !(*this == o); }
};

// The transform `xfrm` holds; a null node holds none.
inline XfrmTransform read_xfrm_transform(const pugi::xml_node& xfrm) {
  XfrmTransform t;
  t.rot = io::attr_i32(xfrm, "rot");
  t.flip_h = read_xsd_bool(xfrm, "flipH", false);
  t.flip_v = read_xsd_bool(xfrm, "flipV", false);
  return t;
}

// Writes `t` as Excel orders the attributes (rot, flipH, flipV); a default member is left out.
inline void write_xfrm_transform(pugi::xml_node xfrm, const XfrmTransform& t) {
  for (const char* name : {"rot", "flipH", "flipV"}) {
    xfrm.remove_attribute(name);
  }
  if (t.rot != 0) {
    xfrm.append_attribute("rot").set_value(t.rot);
  }
  if (t.flip_h) {
    xfrm.append_attribute("flipH").set_value("1");
  }
  if (t.flip_v) {
    xfrm.append_attribute("flipV").set_value("1");
  }
}

// The kinds the drawing edits move and remove.
inline bool is_editable(DrawingObjectKind kind) {
  return kind == DrawingObjectKind::kPicture || kind == DrawingObjectKind::kChart;
}

// Writes `cNvPr/@hidden` as Excel does: `1` when hidden, absent otherwise.
inline void set_cnvpr_hidden(pugi::xml_node cnvpr, bool hidden) {
  if (hidden) {
    io::ensure_attribute(cnvpr, "hidden").set_value("1");
  } else {
    cnvpr.remove_attribute("hidden");
  }
}

// The kinds the shape edits address: a shape, a connector or a group.
inline bool is_shape_kind(DrawingObjectKind kind) {
  return kind == DrawingObjectKind::kShape || kind == DrawingObjectKind::kConnector ||
         kind == DrawingObjectKind::kGroup;
}

// The kinds a rename accepts.
inline bool is_nameable(DrawingObjectKind kind) {
  return is_editable(kind) || kind == DrawingObjectKind::kShape;
}

// The kinds a snapshot captures and a restore places.
inline bool is_snapshot_kind(DrawingObjectKind kind) {
  return is_editable(kind) || is_shape_kind(kind);
}

// The objects a z-order move accepts: the snapshot kinds and slicer frames.
inline bool is_orderable(const pugi::xml_node& anchor, DrawingObjectKind kind) {
  return is_snapshot_kind(kind) || is_slicer_frame(anchor);
}

// Where a top-level element moved to list position `index` goes: before the
// element holding that item once `moving` is out of the list, or at the end
// (a null node).
pugi::xml_node insertion_point(const pugi::xml_node& root, const pugi::xml_node& moving, std::size_t index);

// The position in `items` (the listed anchors of `root`) of the one inside top-level element `top`.
std::size_t list_index_of(const pugi::xml_node& root, const std::vector<pugi::xml_node>& items,
                          const pugi::xml_node& top);

// Appends the empty `col`, `colOff`, `row` and `rowOff` children of an anchor marker, spelled with `prefix`.
void append_marker_parts(pugi::xml_node marker, const std::string& prefix);

// A picture's `spPr/a:xfrm`, a shape's or connector's, or a graphic frame's `xdr:xfrm`.
pugi::xml_node object_xfrm(const pugi::xml_node& anchor);

// Excel lays an object rotated into [45, 135) or [225, 315) degrees out in a
// box with width and height swapped.
bool swaps_box(const pugi::xml_node& xfrm);

// A resolved anchor placement: the anchor's kind, markers and box, and the
// `a:xfrm` rectangle laid out in it.
struct Placement {
  AnchorKind kind = AnchorKind::kOneCell;
  EditAs edit_as = EditAs::kTwoCell;
  AnchorPoint from, to;
  std::int64_t box_w = 0, box_h = 0;
  std::int64_t off_x = 0, off_y = 0;
  std::int64_t cx = 0, cy = 0;
};

// Writes `p` into the top-level `anchor`: its kind, markers or position and
// size, and its object's `a:xfrm` offset and extent.
void place_anchor(pugi::xml_node anchor, const Placement& p);

// Re-lays the top-level `anchor` out as the bounds of its rotated frame when a rotation edit moved the frame
// into or out of a swapped box (`swaps_box`), as Excel does: `a:xfrm` stays, the box swaps about its centre.
void rebox_after_rotation(const Workbook& wb, std::size_t sheet, pugi::xml_node anchor, bool was_swapped);

std::string next_rel_id(const std::vector<io::ooxml::DrawingRel>& rels);

Expected<void, Error> load_rels_doc(const Workbook& wb, const std::string& rels_path, pugi::xml_document& rels_doc);

void append_rel(pugi::xml_document& rels_doc, const std::string& id, std::string_view type, const std::string& target,
                bool external);

// Whether `row` and `col` lie inside the sheet grid.
bool cell_in_range(std::uint32_t row, std::uint32_t col);

// The object filter that admits slicer frames only.
bool is_slicer_object(const pugi::xml_node& anchor, DrawingObjectKind kind);

// The position in `slicers` of the slicer whose frame is `object_id`.
std::optional<std::size_t> slicer_index_of(const std::vector<SlicerInfo>& slicers, std::uint32_t object_id);

}  // namespace drawing_edit
}  // namespace formulon

#endif  // FORMULON_DRAWING_DRAWING_EDIT_INTERNAL_H_
