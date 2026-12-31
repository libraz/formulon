//
// Typed drawing edits: insert images and graphic frames, and place, reorder,
// snapshot, restore and remove drawing objects in a sheet's drawing part.
//
// Every edit parses the drawing part, patches the DOM and re-serialises it,
// so charts, shapes and anything else the part holds stay intact; a part no
// edit touched keeps its bytes. Inserting into a sheet without a drawing
// creates `xl/drawings/drawingN.xml`, its rels part and the sheet's drawing
// relationship. Media parts are `Default`-typed by extension. A chart's part
// and every part reachable from its rels travel with it through snapshot,
// restore and remove.
//
// Refusals: a drawing part (or its rels part) that does not parse fails with
// `kIoDrawingUnparseable`, as does a sheet whose `.xlsb` drawing the reader
// could not lift (still a drawing relationship in `Sheet::unknown_relationships()`);
// bytes that are not a recognised image fail with `kIoImageUnsupported`.
// Edits target worksheets; a chartsheet's drawing is listed but not edited.
// Each edit accepts the kinds it can carry out: remove and anchor take
// pictures and charts (shapes and slicers have their own paths), rename takes
// shapes too, z-order also takes slicers, and snapshot/restore take pictures,
// charts and shapes. Groups, connectors and other frames are refused with
// `kInvalidArgument`; an id no object on the sheet holds fails with
// `kNotFound`.
//
// Row/column edits follow Excel's anchor rules: a move-and-size (two-cell)
// object moves each marker, a marker inside a deleted span collapses to the
// deletion boundary with offset 0, and an object whose span is deleted
// entirely is removed; a move-only (one-cell) object moves its `from` the same
// way and keeps its size; an absolute object never moves.

#ifndef FORMULON_DRAWING_DRAWING_EDIT_H_
#define FORMULON_DRAWING_DRAWING_EDIT_H_

#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "drawing/drawing_xml.h"
#include "utils/error.h"
#include "utils/expected.h"

namespace formulon {

class Workbook;

/// Placement of an inserted image or graphic frame.
struct ImageInsertOptions {
  std::string name;   ///< `cNvPr/@name`; empty yields the locale default (see `insert_graphic_frame`).
  std::string descr;  ///< Alternative text; omitted when empty.
  AnchorKind anchor_kind = AnchorKind::kOneCell;  ///< `kOneCell` or `kTwoCell`.
  EditAs edit_as = EditAs::kTwoCell;              ///< Honoured for `kTwoCell` only.
  std::uint32_t row = 0;                          ///< 0-based top-left cell.
  std::uint32_t col = 0;
  std::int64_t row_off = 0;  ///< EMU offset inside the cell.
  std::int64_t col_off = 0;
  std::int64_t width_emu = 0;   ///< 0 means pixel width x 9525.
  std::int64_t height_emu = 0;  ///< 0 means pixel height x 9525.
};

/// Placement `set_drawing_anchor` applies, in the quantities
/// `list_drawing_objects` reports: the anchor box's top-left marker and the
/// object's unrotated size.
struct DrawingAnchor {
  AnchorKind anchor_kind = AnchorKind::kOneCell;  ///< `kOneCell` or `kTwoCell`.
  EditAs edit_as = EditAs::kTwoCell;              ///< Honoured for `kTwoCell` only.
  std::uint32_t row = 0;                          ///< 0-based top-left cell of the anchor box.
  std::uint32_t col = 0;
  std::int64_t row_off = 0;  ///< EMU offset inside the cell.
  std::int64_t col_off = 0;
  std::int64_t width_emu = 0;   ///< 0 keeps the current width.
  std::int64_t height_emu = 0;  ///< 0 keeps the current height.
};

/// `restore_drawing` flag: restore as a copy with a fresh id, appended on top.
inline constexpr std::uint32_t kDrawingRestoreNewId = 1U;

/// Largest image `insert_image` accepts, in bytes.
// @limit: engine
inline constexpr std::size_t kMaxImageBytes = 32U * 1024U * 1024U;

/// Lists the anchored objects of sheet `sheet`'s drawing in document order,
/// with `image_format` filled for pictures whose media part is present. A
/// sheet without a drawing yields an empty list.
Expected<std::vector<DrawingObject>, Error> list_drawing_objects(const Workbook& wb, std::size_t sheet);

/// Inserts `bytes` as a picture and returns its `cNvPr` id, which is unique
/// within the sheet's drawing. Fails with `kSheetIndexOutOfRange` for a bad sheet,
/// with `kInvalidArgument` for an absolute anchor kind, a negative or 2^31-EMU-or-larger offset or size,
/// or an anchor outside the sheet; with `kSecurityResourceLimit` for an image
/// over `kMaxImageBytes` or a package that would exceed the reader's part or
/// size limits.
Expected<std::uint32_t, Error> insert_image(Workbook& wb, std::size_t sheet, const std::uint8_t* bytes, std::size_t len,
                                            const ImageInsertOptions& options);

/// Appends an `xdr:graphicFrame` holding `graphic_data_xml` (an
/// `a:graphicData` element declaring every prefix it uses but `a`) on top of
/// sheet `sheet`'s drawing, with a new relationship of `rel_type` to the part
/// at `target_part_path`; each `{rId}` in the fragment becomes its id. The
/// caller adds the target part. Returns the frame's `cNvPr` id; an empty
/// `name` yields "<chart word> <id - 1>" in the workbook's locale. Fails like `insert_image`, and with
/// `kInvalidArgument` for a zero size or a fragment that does not parse.
Expected<std::uint32_t, Error> insert_graphic_frame(Workbook& wb, std::size_t sheet,
                                                    const ImageInsertOptions& placement,
                                                    std::string_view graphic_data_xml,
                                                    std::string_view target_part_path, std::string_view rel_type);

/// Distance in EMU from the sheet's top (`row_axis`) or left edge to `line`
/// under the display geometry anchors are laid out with. `sheet` must exist.
std::int64_t sheet_offset_emu(const Workbook& wb, std::size_t sheet, bool row_axis, std::uint32_t line);

/// Moves and resizes the first picture or chart with `object_id`, rewriting
/// only its anchor markers, `editAs` when its value changes, and the
/// `a:off`/`a:ext` of its `a:xfrm` (a chart's `xdr:xfrm`); every other
/// attribute and child is kept, and both branches of an `mc:AlternateContent`
/// move together. A two-cell chart's current size is its anchor box. A
/// picture rotated into [45, 135) or [225, 315) degrees gets an anchor box
/// with width and height swapped about the same centre. A placement equal to
/// the current one writes nothing. Fails like `insert_image` for bad input,
/// with `kNotFound` for an unknown id, and with `kInvalidArgument` for an
/// object of another kind.
Expected<void, Error> set_drawing_anchor(Workbook& wb, std::size_t sheet, std::uint32_t object_id,
                                         const DrawingAnchor& anchor);

/// A partial anchor: each set field replaces the object's current value.
/// The merged anchor keeps the object's kind unless `kind` (one-cell or
/// two-cell) is set. A two-cell anchor made from a one-cell or absolute one
/// takes the `to_*` fields the patch leaves unset from the current size; a
/// one-cell anchor made from a two-cell one keeps the box's size. A two-cell
/// result ignores a set size when a `to_*` field is set, and any other result
/// ignores the `to_*` fields when a size is set, so a read anchor feeds back.
struct DrawingAnchorPatch {
  std::optional<AnchorKind> kind;
  std::optional<EditAs> edit_as;  ///< Honoured for a two-cell result only.
  std::optional<std::uint32_t> from_row;
  std::optional<std::uint32_t> from_col;
  std::optional<std::int64_t> from_row_off;
  std::optional<std::int64_t> from_col_off;
  std::optional<std::uint32_t> to_row;  ///< Two-cell result only.
  std::optional<std::uint32_t> to_col;
  std::optional<std::int64_t> to_row_off;
  std::optional<std::int64_t> to_col_off;
  std::optional<std::int64_t> width_emu;  ///< One-cell or absolute result only.
  std::optional<std::int64_t> height_emu;
};

/// The fields every drawing object carries in its `cNvPr` plus its anchor;
/// an unset field keeps the current value.
struct DrawingCommonPatch {
  std::optional<std::string> name;         ///< Non-empty; duplicates allowed.
  std::optional<std::string> description;  ///< `descr`; empty removes it.
  std::optional<bool> hidden;              ///< `hidden`; false removes it.
  DrawingAnchorPatch anchor;
};

/// Applies `patch` to the picture, chart, shape / connector / group or table
/// slicer frame with `object_id`, all or nothing. The `cNvPr` fields are
/// written on every branch of an `mc:AlternateContent`; the anchor merge goes
/// through the kind's own edit (`set_drawing_anchor`, `update_shape`,
/// `update_slicer`). Fails with `kNotFound` for an unknown id;
/// `kInvalidArgument` for an object no edit models, an empty name, an
/// absolute `kind`, a `to_*` field without a size on a merged anchor that is
/// not two-cell, a size without a `to_*` field on one that is two-cell, a
/// slicer anchor that is not two-cell, or
/// what the kind's edit refuses; `kPreconditionFailed` for a name on a slicer
/// (its name ties the frame to the slicer part).
Expected<void, Error> update_drawing(Workbook& wb, std::size_t sheet, std::uint32_t object_id,
                                     const DrawingCommonPatch& patch);

/// A picture's `a:xfrm` rotation and flips as stored.
struct PictureTransform {
  std::int32_t rotation = 0;  ///< `rot` in 60000ths of a degree.
  bool flip_h = false;        ///< `flipH`.
  bool flip_v = false;        ///< `flipV`.
};

/// The fields of the transform an update sets; an unset field keeps the current value.
struct PictureTransformPatch {
  std::optional<std::int32_t> rotation;  ///< 0 removes `rot`.
  std::optional<bool> flip_h;            ///< false removes the attribute.
  std::optional<bool> flip_v;
};

/// The transform of the picture with `object_id` (whether or not its media exists), or no value when the sheet
/// holds no picture with that id. Fails with `kIoDrawingUnparseable` for a drawing that does not parse.
Expected<std::optional<PictureTransform>, Error> get_picture_transform(const Workbook& wb, std::size_t sheet,
                                                                       std::uint32_t object_id);

/// Applies `picture` (rotation and flips) and then `common` (as `update_drawing`, so an anchor resolves against the
/// new rotation) to the picture with `object_id`; the drawing is left as it was when either half fails. A rotation
/// change alone never moves the anchor, and a transform equal to the current one writes nothing. Either pointer may
/// be null. Fails with `kNotFound` for an unknown id and `kInvalidArgument` for an object that is not a picture.
Expected<void, Error> update_picture(Workbook& wb, std::size_t sheet, std::uint32_t object_id,
                                     const DrawingCommonPatch* common, const PictureTransformPatch* picture);

/// Renames the first picture, chart or shape with `object_id`. Duplicate
/// names are allowed. Fails with `kInvalidArgument` for an empty `name` or an
/// object of another kind, and with `kNotFound` for an unknown id.
Expected<void, Error> set_drawing_name(Workbook& wb, std::size_t sheet, std::uint32_t object_id, std::string_view name);

/// Moves the first picture, chart, shape or slicer with `object_id` so it becomes item
/// `index` of `list_drawing_objects`, whose order is the z-order (0 is the
/// back). The unit moved is the object's top-level element, a whole
/// `mc:AlternateContent` included. Fails with `kNotFound` for an unknown id,
/// `kInvalidArgument` for an object of another kind and `kIndexOutOfRange`
/// for an `index` past the last item; an unchanged order writes nothing.
Expected<void, Error> set_drawing_z_order(Workbook& wb, std::size_t sheet, std::uint32_t object_id,
                                          std::uint32_t index);

/// Captures the first picture, chart or shape with `object_id` as opaque versioned
/// bytes: its list position, its top-level element, the relationships it
/// names with their parts, and every part reachable from those parts' rels
/// (a chart's style, colors, user shapes and embeddings) with the rels parts.
/// Fails with `kNotFound` for an unknown id and `kInvalidArgument` for an
/// object of another kind.
Expected<std::vector<std::uint8_t>, Error> snapshot_drawing(const Workbook& wb, std::size_t sheet,
                                                            std::uint32_t object_id);

/// Puts a `snapshot_drawing` capture (current or earlier version) back and
/// returns the object's id. An object with the same id is replaced, the
/// parts it reaches are rewritten in place, and the capture returns to its
/// recorded list position; with `kDrawingRestoreNewId` it is added as a copy
/// with a fresh id (and no `a16:creationId`) on top, its chart parts copied
/// to fresh paths. A part whose path is free is written there; a media part
/// with identical bytes is shared; any other occupied path takes a fresh one
/// and the rels naming it are re-pointed. Fails with `kInvalidArgument` for
/// malformed bytes, unknown flags or an id held by another kind of object,
/// and with the package limits of `insert_image`.
Expected<std::uint32_t, Error> restore_drawing(Workbook& wb, std::size_t sheet, const std::uint8_t* bytes,
                                               std::size_t len, std::uint32_t flags);

/// Removes the object with `object_id` whatever its kind: a picture or chart,
/// plus the relationships it named and the parts (a chart's part and its
/// dependents) nothing else references; a shape, connector or group with its
/// children (`remove_shape`); a table slicer with its frame, and its cache
/// once unused (`remove_slicer`). A drawing part left empty goes with the
/// sheet's link to it. Fails with `kNotFound` for an unknown id and
/// `kInvalidArgument` for an object no edit models (SmartArt, a content part).
Expected<void, Error> remove_drawing(Workbook& wb, std::size_t sheet, std::uint32_t object_id);

/// The refusals of `remove_drawing` made before the workbook changes.
Expected<void, Error> check_remove_drawing(const Workbook& wb, std::size_t sheet, std::uint32_t object_id);

/// What a row (`row_axis`) or column edit of `count` lines at `index` needs
/// measured before the lines move: the extent of each move-only slicer frame
/// (which stores no size) by `cNvPr/@id`, and the span of the lines a delete
/// removes, which moves a group's own frame. For a delete covering a
/// move-and-size object, also the first line of the sheet's used range on the
/// other axis (`io::cell_anchor_deleted`).
struct DrawingLineMeasure {
  std::vector<std::pair<std::uint32_t, std::int64_t>> slicer_extents;
  std::int64_t deleted_extent = 0;
  std::uint32_t used_across = 0;
};

/// Takes the `DrawingLineMeasure` of sheet `sheet` before the edit.
DrawingLineMeasure measure_drawing_lines(const Workbook& wb, std::size_t sheet, std::uint32_t index,
                                         std::uint32_t count, bool is_delete, bool row_axis);

/// Moves sheet `sheet`'s anchors for a row (`row_axis`) or column edit of
/// `count` lines at `index`, after the sheet's own cells and layout moved. A
/// delete covering every line of a move-and-size object removes it with the
/// parts only it used, and the drawing part once it is empty; one starting
/// before the used range on the other axis stays without a size. A move-only
/// slicer frame keeps its measured size, and a group moved by the edit moves
/// its own frame by the lines inserted or deleted (`before`, taken by
/// `measure_drawing_lines`). Returns the `cNvPr/@id` of each removed object.
/// A drawing that does not parse is left untouched.
std::vector<std::uint32_t> shift_drawing_anchors(Workbook& wb, std::size_t sheet, std::uint32_t index,
                                                 std::uint32_t count, bool is_delete, bool row_axis,
                                                 const DrawingLineMeasure& before = {});

}  // namespace formulon

#endif  // FORMULON_DRAWING_DRAWING_EDIT_H_
