//
// Typed access to the drawing shapes of a sheet: `xdr:sp` (shapes and text
// boxes), `xdr:cxnSp` (lines and connectors) and `xdr:grpSp` (groups).
//
// Like the picture and chart edits, every edit parses the sheet's drawing
// part, patches the DOM and re-serialises it. An update rewrites only the
// fields `ShapeSpec::fields` names; the rest of the shape's XML (geometry
// guides, effects, style references, hyperlinks, text formatting, children of
// a group) is kept. A shape the model cannot express is listed with its
// unrepresentable fields reported as empty and passes through verbatim until
// it is updated or removed.
//
// Only top-level anchors are listed; the children of a group are not. A shape
// inside an `mc:AlternateContent` is read and updated through its first
// `mc:Choice` only. Edits target worksheets (see `drawing_edit.h`).

#ifndef FORMULON_DRAWING_SHAPE_EDIT_H_
#define FORMULON_DRAWING_SHAPE_EDIT_H_

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <vector>

#include "chart/chart_model.h"
#include "drawing/drawing_edit.h"
#include "drawing/drawing_xml.h"
#include "drawing/shape_text_body.h"
#include "styles.h"
#include "utils/error.h"
#include "utils/expected.h"

namespace formulon {

class Workbook;

/// A listed shape. `object` carries id, kind (shape, connector or group),
/// anchor, size, name, description and hidden flag as `list_drawing_objects`
/// reports them.
/// One end of a connector glued to a shape (`a:stCxn` / `a:endCxn`).
struct ShapeConnection {
  std::uint32_t object_id = 0;   ///< `@id`: the `cNvPr/@id` of the shape glued to.
  std::uint32_t site_index = 0;  ///< `@idx`: the connection site on that shape, from 0.
  bool operator==(const ShapeConnection& o) const { return object_id == o.object_id && site_index == o.site_index; }
};

/// `a:bodyPr/@vert`, the text direction (`ST_TextVerticalType`).
enum class ShapeTextVert : std::int32_t {
  kHorz = 0,
  kVert = 1,
  kVert270 = 2,
  kEaVert = 3,
  kWordArtVert = 4,
  kWordArtVertRtl = 5,
  kMongolianVert = 6
};

/// One `a:prstGeom/a:avLst/a:gd` adjust value, `fmla="val <value>"`, in the preset's raw DrawingML units.
struct ShapeAdjust {
  std::string name;  ///< `@name`: `adj`, `adj1`, ...
  std::int32_t value = 0;
  bool operator==(const ShapeAdjust& o) const { return name == o.name && value == o.value; }
};

/// One adjust-value edit: a value writes `fmla="val <value>"`, unset removes the guide so the preset default applies.
struct ShapeAdjustPatch {
  std::string name;
  std::optional<std::int32_t> value;
};

/// Most adjust edits one patch may carry.
inline constexpr std::size_t kMaxAdjustPatches = 64;  // @limit: engine

struct ShapeInfo {
  DrawingObject object;
  std::string prst;  ///< `a:prstGeom/@prst`; empty for custom geometry or a group.
  /// The `a:avLst` guides stated as `val <int32>`, in document order; a guide holding another formula is not listed.
  std::vector<ShapeAdjust> adjust_values;
  std::string text;       ///< Paragraphs joined with `\n`; empty for connectors and groups.
  bool text_box = false;  ///< `cNvSpPr/@txBox`.
  /// `txBody/a:bodyPr/@vert` as stated; unset when absent (Excel keeps it absent) or not a known token.
  std::optional<ShapeTextVert> text_vert;
  std::int32_t rotation = 0;  ///< `a:xfrm/@rot` in 60000ths of a degree, as stored.
  bool flip_h = false;        ///< `a:xfrm/@flipH`.
  bool flip_v = false;        ///< `a:xfrm/@flipV`.
  /// The `spPr` fill and outline as the chart paint model reads them; `other`
  /// marks a gradient, pattern or picture paint the record cannot state.
  ChartFill paint_fill;
  ChartLine paint_line;
  /// A connector's glued start and end; unset when that end is free or the object is not a connector.
  std::optional<ShapeConnection> start_connection;
  std::optional<ShapeConnection> end_connection;
  /// The text-frame properties as `read_text_props` reads them; all unset for a connector, a group or a
  /// shape without a text body.
  ShapeTextProps text_props;
};

/// `ShapeSpec::fields` bits: the fields an insert or update applies.
namespace shape_field {
inline constexpr std::uint32_t kName = 1U << 0;
inline constexpr std::uint32_t kPrst = 1U << 1;
inline constexpr std::uint32_t kAnchor = 1U << 2;
inline constexpr std::uint32_t kText = 1U << 3;
inline constexpr std::uint32_t kTextBox = 1U << 4;
inline constexpr std::uint32_t kRotation = 1U << 5;
inline constexpr std::uint32_t kHidden = 1U << 6;
inline constexpr std::uint32_t kFlipH = 1U << 7;
inline constexpr std::uint32_t kFlipV = 1U << 8;
inline constexpr std::uint32_t kTextVert = 1U << 9;
inline constexpr std::uint32_t kTextAnchor = 1U << 10;
inline constexpr std::uint32_t kTextAlign = 1U << 11;
inline constexpr std::uint32_t kTextInsetLeft = 1U << 12;
inline constexpr std::uint32_t kTextInsetTop = 1U << 13;
inline constexpr std::uint32_t kTextInsetRight = 1U << 14;
inline constexpr std::uint32_t kTextInsetBottom = 1U << 15;
inline constexpr std::uint32_t kFontSize = 1U << 16;
inline constexpr std::uint32_t kFontColor = 1U << 17;
inline constexpr std::uint32_t kAll = (1U << 18) - 1U;
}  // namespace shape_field

/// Values for an insert or update; fields outside `fields` are ignored.
/// The anchor reads as `DrawingObject` does: `from` and `to` markers (an
/// absolute anchor's position is `from.col_off` = x, `from.row_off` = y) and
/// `cx`/`cy` for one-cell and absolute anchors (a two-cell anchor's size is
/// its box).
struct ShapeSpec {
  std::uint32_t fields = 0;
  std::string name;
  std::string prst;
  std::string text;
  bool text_box = false;
  std::optional<ShapeTextVert> text_vert;  ///< `kTextVert`; unset removes `vert`. A shape only.
  /// `kTextAnchor` .. `kFontColor`, one bit per member; a key whose bit is set and whose value is unset is
  /// removed. A shape only.
  ShapeTextProps text_props;
  AnchorKind anchor_kind = AnchorKind::kTwoCell;
  EditAs edit_as = EditAs::kTwoCell;
  AnchorPoint from;
  AnchorPoint to;
  std::int64_t cx = 0;
  std::int64_t cy = 0;
  std::int32_t rotation = 0;  ///< 60000ths of a degree, stored as given; 0 removes `rot`.
  bool flip_h = false;        ///< `kFlipH`; false removes the attribute.
  bool flip_v = false;        ///< `kFlipV`.
  bool hidden = false;
  /// Fill and outline edits in the chart paint model, applied whatever
  /// `fields` says; a Clear field returns that part to the style's paint.
  ChartFillPatch paint_fill;
  ChartLinePatch paint_line;
  /// Adjust-value edits by guide name, applied whatever `fields` says and after a `kPrst` change (which drops every
  /// guide); a guide the patch does not name is kept. A name the preset does not define is stored as given.
  std::vector<ShapeAdjustPatch> adjust_values;
};

/// The shapes, connectors and groups of sheet `sheet`'s drawing in z-order
/// (back first). A sheet without a drawing yields an empty list. Fails like
/// `list_drawing_objects`.
Expected<std::vector<ShapeInfo>, Error> list_shapes(const Workbook& wb, std::size_t sheet);

/// Appends a shape on top and returns its `cNvPr` id. `kAnchor` is required;
/// an unset or empty `prst` is `rect`, the name defaults to `default_shape_name`.
/// A `prst` naming a line or connector geometry makes an `xdr:cxnSp`, which
/// carries no text. The new object carries the `xdr:style` Excel writes for
/// its kind and, unless it is a connector, Excel's default text body; a text
/// box also states its white fill and grey outline, which `paint_fill`
/// replaces and `paint_line` edits member by member. The text keys apply over
/// that default body. A sheet without a drawing gets one. Fails with
/// `kSheetIndexOutOfRange` for a bad sheet, `kInvalidArgument` for a missing anchor, a `prst` that is not
/// an ECMA-376 `ST_ShapeType` name, a paint patch `write_paint_properties`
/// refuses, an offset or size outside [0, 2^31) EMU, a cell outside the
/// sheet, a two-cell `to` cell in an earlier row or column than the `from`
/// cell (an end before the start inside one cell is kept), a fill or outline that is not solid,
/// none or unset, text with control characters, or an adjust-value edit with a bad or repeated name or a target
/// without preset geometry; with `kSecurityResourceLimit` for more than `kMaxAdjustPatches` adjust edits.
Expected<std::uint32_t, Error> insert_shape(Workbook& wb, std::size_t sheet, const ShapeSpec& spec);

/// Applies the fields `spec.fields` names to the shape, connector or group
/// with `object_id`. An anchor of another kind converts the anchor. `text`,
/// `text_vert`, `text_box` and the text-frame keys write nothing when the
/// input equals what `list_shapes` reads; any other value applies to a shape
/// only, and on a connector or group fails with `kInvalidArgument`. They apply
/// in the order text, text direction, text-frame keys. New text keeps the
/// first paragraph's properties and first run's formatting, and the last
/// paragraph keeps a paragraph mark that differs from that formatting. Fails
/// like `insert_shape` and `write_text_props`, with `kNotFound` for an unknown
/// id, and with `kInvalidArgument` for an object of another kind.
Expected<void, Error> update_shape(Workbook& wb, std::size_t sheet, std::uint32_t object_id, const ShapeSpec& spec);

/// Applies `common` (the `cNvPr` fields and anchor, as `update_drawing`) and
/// `shape` (as the spec overload) to the object with `object_id` as one edit:
/// both halves are checked before anything is written, so nothing changes on
/// failure. Either pointer may be null; both null is a no-op.
Expected<void, Error> update_shape(Workbook& wb, std::size_t sheet, std::uint32_t object_id,
                                   const DrawingCommonPatch* common, const ShapeSpec* shape);

/// Removes the shape, connector or group (with its children) with `object_id`,
/// the relationships only it named, and a drawing part left empty with the
/// sheet's link to it. Fails as `update_shape` for an unknown id or an object
/// of another kind.
Expected<void, Error> remove_shape(Workbook& wb, std::size_t sheet, std::uint32_t object_id);

}  // namespace formulon

#endif  // FORMULON_DRAWING_SHAPE_EDIT_H_
