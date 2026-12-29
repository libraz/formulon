"""Drawing codecs: anchors, placements, shapes, pictures, slicers and drawing-object patches, packed for the engine
and decoded from it.

``_workbook`` re-exports each name, so ``formulon._workbook.<name>`` keeps resolving.
"""

from __future__ import annotations

from typing import Any, Dict, Mapping, Optional, Sequence, cast

from . import _structs as S
from ._c import LIB, _argument_message, _require_bool, _require_number, _require_record, _sint, _uint
from ._drawing_records import (
    DrawingAnchor,
    DrawingAnchorInput,
    DrawingPlacementInput,
    DrawingProperties,
    ShapeConnection,
    ShapeEffectiveStyle,
    ShapeInput,
    ShapeProperties,
    SlicerInput,
    SlicerProperties,
)
from ._enums import (
    AnchorEditAs,
    AnchorKind,
    DrawingObjectKind,
    FontScheme,
    ImageFormat,
    ShapeTextAlign,
    ShapeTextAnchor,
    ShapeTextVert,
    SlicerCrossFilter,
    SlicerSortOrder,
    _enum,
    _enum_or_none,
)
from ._image_records import ImageInfo
from ._marshal import _ArgScope, _finite, _opt_cstr, _tristate_default
from ._paint_codec import (
    _chart_fill_fields,
    _chart_line_fields,
    _drawing_color_fields,
    _read_chart_fill,
    _read_chart_line,
    _read_drawing_color,
    _shape_paint_read,
)
from ._paint_records import ChartFill, ChartLine, DrawingColor
from ._patch_codec import _PATCH_CLEAR, _PATCH_SET, _encode_clearable_patch


def _read_image_info(ptr: int) -> ImageInfo:
    """Decode an image info struct."""
    d = S.IMAGE_INFO.unpack(LIB, ptr)
    return ImageInfo(format=_enum(ImageFormat, d["format"]), width_px=d["width_px"], height_px=d["height_px"])


_ANCHOR_FIELDS = (
    ("from_row", "coordinate"),
    ("from_col", "coordinate"),
    ("from_row_offset_emu", 64),
    ("from_col_offset_emu", 64),
    ("to_row", "coordinate"),
    ("to_col", "coordinate"),
    ("to_row_offset_emu", 64),
    ("to_col_offset_emu", 64),
    ("width_emu", 64),
    ("height_emu", 64),
)


def _anchor_input(anchor: Optional[DrawingAnchorInput], path: str) -> DrawingAnchorInput:
    """``anchor`` itself, or the all-omitted anchor for ``None``; ``TypeError`` for any other type."""
    if anchor is None:
        return DrawingAnchorInput()
    if not isinstance(anchor, DrawingAnchorInput):
        raise TypeError(_argument_message(path, "must be a DrawingAnchorInput or None"))
    return anchor


def _anchor_fields(anchor: Optional[DrawingAnchorInput], path: str) -> Dict[str, int]:
    """The ``fm_drawing_anchor_t`` fields of an anchor to add; an omitted field is ``0`` (the default kind)."""
    anchor = _anchor_input(anchor, path)
    fields: Dict[str, int] = {
        "kind": _sint(AnchorKind.DEFAULT if anchor.kind is None else anchor.kind, f"{path}.kind"),
        "edit_as": _sint(AnchorEditAs.DEFAULT if anchor.edit_as is None else anchor.edit_as, f"{path}.edit_as"),
    }
    for key, how in _ANCHOR_FIELDS:
        value = getattr(anchor, key)
        if value is None:
            continue
        where = f"{path}.{key}"
        fields[key] = _sint(value, where, 64) if how == 64 else _uint(value, where, role=how)
    return fields


def _anchor_patch_fields(anchor: Optional[DrawingAnchorInput], path: str = "anchor") -> Dict[str, int]:
    """The ``fm_drawing_anchor_patch_t`` fields of an anchor merge; an omitted field is left ``KEEP``."""
    anchor = _anchor_input(anchor, path)
    fields: Dict[str, int] = {}
    if anchor.kind is not None:
        fields["kind"] = _sint(anchor.kind, f"{path}.kind")
    if anchor.edit_as is not None:
        fields["edit_as"] = _sint(anchor.edit_as, f"{path}.edit_as")
    for key, how in _ANCHOR_FIELDS:
        value = getattr(anchor, key)
        if value is not None:
            where = f"{path}.{key}"
            fields[key] = _sint(value, where, 64) if how == 64 else _uint(value, where, role=how)
    for key in list(fields):
        fields[key + "_op"] = _PATCH_SET
    return fields


def _placement_fields(scope: _ArgScope, placement: Optional[DrawingPlacementInput], label: str) -> Dict[str, Any]:
    """The ``fm_drawing_placement_spec_t`` fields of ``placement`` (named ``label``); ``None`` is the default one."""
    if placement is None:
        placement = DrawingPlacementInput()
    elif not isinstance(placement, DrawingPlacementInput):
        raise TypeError(_argument_message(label, "must be a DrawingPlacementInput or None"))
    fields: Dict[str, Any] = {
        "name": scope.opt_cstr(placement.name, path=f"{label}.name"),
        "description": scope.opt_cstr(placement.description, path=f"{label}.description"),
        "anchor": _anchor_fields(placement.anchor, f"{label}.anchor"),
    }
    if placement.hidden is not None:
        fields["hidden"] = _tristate_default(_require_bool(placement.hidden, f"{label}.hidden"), f"{label}.hidden")
    return fields


def _shape_paint_patch(name: str, value: object, scope: _ArgScope, *, clear: bool, path: str = "") -> Dict[str, object]:
    """The nested ``fill`` / ``line`` patch of a shape patch.

    ``clear`` sets every member to ``CLEAR``, which removes the shape's own element; ``none`` cannot be cleared
    and is set false instead. A :class:`ChartFill` / :class:`ChartLine` sets each member it states and clears
    the ones it leaves ``None``; one that reads ``other`` states nothing and keeps the stored paint. A mapping
    is a :class:`ChartFillPatch` / :class:`ChartLinePatch`; ``None`` keeps everything. ``path`` is the path of
    the enclosing patch, empty at the top.
    """
    where = f"{path}.{name}" if path else name
    spec = _FILL_PATCH_SPEC if name == "fill" else _LINE_PATCH_SPEC
    if clear:
        out: Dict[str, object] = {field_name + "_op": _PATCH_CLEAR for _, field_name, _ in spec}
        out.update(none_op=_PATCH_SET, none=0)
        return out
    if value is None:
        return {}
    record_type = ChartFill if name == "fill" else ChartLine
    if isinstance(value, record_type):
        if value.other:
            return {}
        value = {key: getattr(value, key) for key, _, _ in spec}
    elif not isinstance(value, Mapping):
        raise TypeError(_argument_message(where, f"must be a {record_type.__name__}, a patch or None"))
    clearable = _FILL_PATCH_CLEARABLE if name == "fill" else _LINE_PATCH_CLEARABLE
    return _encode_clearable_patch(spec, clearable, value, where, scope, _PAINT_PATCH_READ_ONLY)


def _adjust_array(
    scope: _ArgScope, adjust_values: object, *, patch: bool, path: str = "adjust_values"
) -> Dict[str, Any]:
    """The ``adjust_values`` pointer and count of a shape spec or patch.

    A patch maps a name to its new value or ``None`` (remove the guide); a spec maps a name to its value.
    """
    if not isinstance(adjust_values, Mapping):
        raise TypeError(_argument_message(path, "must be a mapping of guide name to value"))
    if not adjust_values:
        return {}
    layout = S.SHAPE_ADJUST_PATCH if patch else S.SHAPE_ADJUST
    array = scope.struct_array(layout, len(adjust_values))
    for i, (name, value) in enumerate(adjust_values.items()):
        if not isinstance(name, str):
            raise TypeError(_argument_message(path, "has a key that is not a str"))
        where = f"{path}.{name}"
        slot: Dict[str, Any] = {"name": scope.cstr(name, path=where)}
        if patch:
            slot["value_op"] = _PATCH_CLEAR if value is None else _PATCH_SET
        if value is not None or not patch:
            slot["value"] = _sint(value, where)
        layout.pack(LIB, array + i * layout.size, slot)
    return {"adjust_values": array, "adjust_values_count": len(adjust_values)}


# The shape text keys by value type: enumerations, and numbers in points.
_SHAPE_TEXT_ENUM_KEYS = ("text_anchor", "text_align")
_SHAPE_TEXT_NUMBER_KEYS = (
    "text_inset_left_pt",
    "text_inset_top_pt",
    "text_inset_right_pt",
    "text_inset_bottom_pt",
    "font_size_pt",
)


def _pack_shape_spec(scope: _ArgScope, spec: ShapeInput) -> int:
    """Build an ``fm_shape_spec_t`` from a :class:`ShapeInput`; a ``None`` field is left at its zero default."""
    _require_record(spec, ShapeInput, "spec", "ShapeInput")
    ptr = scope.struct(S.SHAPE_SPEC)
    values: Dict[str, Any] = {
        "placement": _placement_fields(scope, spec, "spec"),
        "fill": _chart_fill_fields(spec.fill, scope, "spec.fill"),
        "line": _chart_line_fields(spec.line, scope, "spec.line"),
    }
    if spec.rotation_deg is not None:
        values["rotation_deg"] = _require_number(spec.rotation_deg, "spec.rotation_deg", finite=False)
    if spec.text_box is not None:
        values["text_box"] = _require_bool(spec.text_box, "spec.text_box")
    values["preset_geometry"] = scope.opt_cstr(spec.preset_geometry, path="spec.preset_geometry")
    values["text"] = scope.opt_cstr(spec.text, path="spec.text")
    for name in ("flip_h", "flip_v"):
        flag = getattr(spec, name)
        if flag is not None:
            values[name] = _tristate_default(_require_bool(flag, f"spec.{name}"), f"spec.{name}")
    if spec.adjust_values is not None:
        values.update(_adjust_array(scope, spec.adjust_values, patch=False, path="spec.adjust_values"))
    if spec.text_vert is not None:
        values["has_text_vert"] = 1
        values["text_vert"] = _sint(spec.text_vert, "spec.text_vert")
    for name in _SHAPE_TEXT_ENUM_KEYS:
        value = getattr(spec, name)
        if value is not None:
            values["has_" + name] = 1
            values[name] = _sint(value, f"spec.{name}")
    for name in _SHAPE_TEXT_NUMBER_KEYS:
        value = getattr(spec, name)
        if value is not None:
            values["has_" + name] = 1
            values[name] = _finite(value, f"spec.{name}")
    if spec.font_color is not None:
        values["font_color"] = _drawing_color_fields(spec.font_color, "spec.font_color", scope)
    S.SHAPE_SPEC.pack(LIB, ptr, values)
    return ptr


def _pack_shape_patch(
    scope: _ArgScope,
    preset_geometry,
    text,
    text_box,
    fill,
    line,
    rotation_deg,
    flip_h=None,
    flip_v=None,
    adjust_values=None,
    text_vert=None,
    text_anchor=None,
    text_align=None,
    text_inset_left_pt=None,
    text_inset_top_pt=None,
    text_inset_right_pt=None,
    text_inset_bottom_pt=None,
    font_size_pt=None,
    font_color=None,
    clear: Sequence[str] = (),
) -> int:
    """Build an ``fm_shape_patch_t``; a ``None`` argument is a field left ``KEEP``, a name in ``clear``
    (``"fill"``, ``"line"``, ``"text_vert"`` or one of the other text keys) removes the shape's own paint or text
    property.

    ``fill`` / ``line`` are a :class:`ChartFill` / :class:`ChartLine` or a patch mapping (see
    :func:`_shape_paint_patch`); ``rotation_deg`` is in degrees.
    """
    ptr = scope.struct(S.SHAPE_PATCH)
    values: Dict[str, Any] = {
        "fill": _shape_paint_patch("fill", fill, scope, clear="fill" in clear),
        "line": _shape_paint_patch("line", line, scope, clear="line" in clear),
    }
    if rotation_deg is not None:
        values["rotation_deg_op"] = _PATCH_SET
        values["rotation_deg"] = _require_number(rotation_deg, "rotation_deg", finite=False)
    if text_box is not None:
        values["text_box_op"] = _PATCH_SET
        values["text_box"] = _require_bool(text_box, "text_box")
    if preset_geometry is not None:
        values["preset_geometry_op"] = _PATCH_SET
        values["preset_geometry"] = scope.cstr(preset_geometry, path="preset_geometry")
    if text is not None:
        values["text_op"] = _PATCH_SET
        values["text"] = scope.cstr(text, path="text")
    for name, flag in (("flip_h", flip_h), ("flip_v", flip_v)):
        if flag is not None:
            values[name + "_op"] = _PATCH_SET
            values[name] = int(_require_bool(flag, name))
    if adjust_values is not None:
        values.update(_adjust_array(scope, adjust_values, patch=True))
    if "text_vert" in clear:
        values["text_vert_op"] = _PATCH_CLEAR
    elif text_vert is not None:
        values["text_vert_op"] = _PATCH_SET
        values["text_vert"] = _sint(text_vert, "text_vert")
    text_keys = {
        "text_anchor": text_anchor,
        "text_align": text_align,
        "text_inset_left_pt": text_inset_left_pt,
        "text_inset_top_pt": text_inset_top_pt,
        "text_inset_right_pt": text_inset_right_pt,
        "text_inset_bottom_pt": text_inset_bottom_pt,
        "font_size_pt": font_size_pt,
        "font_color": font_color,
    }
    for name, value in text_keys.items():
        if name in clear:
            values[name + "_op"] = _PATCH_CLEAR
        elif value is not None:
            values[name + "_op"] = _PATCH_SET
            if name == "font_color":
                values["font_color"] = _drawing_color_fields(value, "font_color", scope)
            elif name in _SHAPE_TEXT_ENUM_KEYS:
                values[name] = _sint(value, name)
            else:
                values[name] = _finite(value, name)
    S.SHAPE_PATCH.pack(LIB, ptr, values)
    return ptr


def _pack_picture_patch(scope: _ArgScope, rotation_deg, flip_h, flip_v) -> int:
    """Build an ``fm_picture_patch_t``; a ``None`` argument is a field left ``KEEP``."""
    ptr = scope.struct(S.PICTURE_PATCH)
    values: Dict[str, Any] = {}
    if rotation_deg is not None:
        values["rotation_deg_op"] = _PATCH_SET
        values["rotation_deg"] = _require_number(rotation_deg, "rotation_deg", finite=False)
    for name, flag in (("flip_h", flip_h), ("flip_v", flip_v)):
        if flag is not None:
            values[name + "_op"] = _PATCH_SET
            values[name] = int(_require_bool(flag, name))
    S.PICTURE_PATCH.pack(LIB, ptr, values)
    return ptr


def _pack_slicer_spec(scope: _ArgScope, spec: SlicerInput) -> int:
    """Build an ``fm_slicer_spec_t`` from a :class:`SlicerInput`; a ``None`` field is left at its zero default."""
    if not isinstance(spec, SlicerInput):
        raise TypeError(_argument_message("spec", "must be a SlicerInput"))
    ptr = scope.struct(S.SLICER_SPEC)
    values: Dict[str, Any] = {"placement": _placement_fields(scope, spec, "spec")}
    if spec.column_count is not None:
        values["column_count"] = _uint(spec.column_count, "spec.column_count")
    if spec.sort_order is not None:
        values["sort_order"] = _sint(spec.sort_order, "spec.sort_order")
    if spec.cross_filter is not None:
        values["cross_filter"] = _sint(spec.cross_filter, "spec.cross_filter")
    if spec.row_height_pt is not None:
        values["row_height_pt"] = _require_number(spec.row_height_pt, "spec.row_height_pt", finite=False)
    values["caption"] = scope.opt_cstr(spec.caption, path="spec.caption")
    values["style_name"] = scope.opt_cstr(spec.style_name, path="spec.style_name")
    S.SLICER_SPEC.pack(LIB, ptr, values)
    return ptr


def _pack_slicer_patch(
    scope: _ArgScope,
    caption,
    style_name,
    column_count,
    row_height_pt,
    sort_order,
    cross_filter,
    clear: Sequence[str] = (),
) -> int:
    """Build an ``fm_slicer_patch_t``; a ``None`` argument is a field left ``KEEP``, a name in ``clear`` is ``CLEAR``."""
    ptr = scope.struct(S.SLICER_PATCH)
    values: Dict[str, Any] = {}
    if column_count is not None:
        values["column_count"] = _uint(column_count, "column_count")
    if row_height_pt is not None:
        values["row_height_pt"] = _require_number(row_height_pt, "row_height_pt", finite=False)
    if sort_order is not None:
        values["sort_order"] = _sint(sort_order, "sort_order")
    if cross_filter is not None:
        values["cross_filter"] = _sint(cross_filter, "cross_filter")
    for key, text_value in (("caption", caption), ("style_name", style_name)):
        if text_value is not None:
            values[key] = scope.cstr(text_value, path=key)
    for key in list(values):
        values[key + "_op"] = _PATCH_SET
    for key in clear:
        values[key + "_op"] = _PATCH_CLEAR
    S.SLICER_PATCH.pack(LIB, ptr, values)
    return ptr


def _pack_drawing_patch(scope: _ArgScope, name, description, hidden, anchor, clear: Sequence[str] = ()) -> int:
    """Build an ``fm_drawing_patch_t``; a ``None`` argument is a field left ``KEEP``, a name in ``clear`` is ``CLEAR``.

    ``anchor`` is a :class:`DrawingAnchorInput` merged into the object's anchor.
    """
    ptr = scope.struct(S.DRAWING_PATCH)
    values: Dict[str, Any] = {}
    if name is not None:
        values["name"] = scope.cstr(name, path="name")
        values["name_op"] = _PATCH_SET
    if description is not None:
        values["description"] = scope.cstr(description, path="description")
        values["description_op"] = _PATCH_SET
    if hidden is not None:
        values["hidden"] = _require_bool(hidden, "hidden")
        values["hidden_op"] = _PATCH_SET
    for key in clear:
        values[key + "_op"] = _PATCH_CLEAR
    if anchor is not None:
        values["anchor"] = _anchor_patch_fields(anchor)
    S.DRAWING_PATCH.pack(LIB, ptr, values)
    return ptr


# (patch key, C field, scalar kind) per patch struct.
_FILL_PATCH_SPEC = (
    ("color", "color", "drawing_color"),
    ("transparency_pct", "transparency_pct", "f64"),
    ("none", "none", "bool"),
)
_LINE_PATCH_SPEC = (
    ("color", "color", "drawing_color"),
    ("transparency_pct", "transparency_pct", "f64"),
    ("width_pt", "width_pt", "f64"),
    ("dash", "dash", "i32"),
    ("none", "none", "bool"),
    ("head_end", "head_end", "line_end"),
    ("tail_end", "tail_end", "line_end"),
)
_FILL_PATCH_CLEARABLE = ("color", "transparency_pct")
_LINE_PATCH_CLEARABLE = ("color", "transparency_pct", "width_pt", "dash", "head_end", "tail_end")
# The key a fill or line read back carries that a patch passes through and the engine ignores.
_PAINT_PATCH_READ_ONLY = ("other",)


def _drawing_anchor_from(d: Dict[str, Any]) -> DrawingAnchor:
    return DrawingAnchor(
        kind=_enum(AnchorKind, d["kind"]),
        edit_as=_enum(AnchorEditAs, d["edit_as"]),
        from_row=d["from_row"],
        from_col=d["from_col"],
        from_row_offset_emu=d["from_row_offset_emu"],
        from_col_offset_emu=d["from_col_offset_emu"],
        to_row=d["to_row"],
        to_col=d["to_col"],
        to_row_offset_emu=d["to_row_offset_emu"],
        to_col_offset_emu=d["to_col_offset_emu"],
        width_emu=d["width_emu"],
        height_emu=d["height_emu"],
    )


def _drawing_object_from(d: Dict[str, Any]) -> DrawingProperties:
    return DrawingProperties(
        object_id=d["object_id"],
        kind=_enum(DrawingObjectKind, d["kind"]),
        name=LIB.read_cstr(d["name"]),
        description=LIB.read_cstr(d["description"]) or None,
        hidden=bool(d["hidden"]),
        anchor=_drawing_anchor_from(d["anchor"]),
    )


def _shape_from(d: Dict[str, Any]) -> ShapeProperties:
    return ShapeProperties(
        object_id=d["object_id"],
        kind=_enum(DrawingObjectKind, d["kind"]),
        preset_geometry=LIB.read_optional_cstr(d["preset_geometry"]),
        text=LIB.read_cstr(d["text"]),
        text_box=bool(d["text_box"]),
        fill=_shape_paint_read(_read_chart_fill(d["fill"])),
        line=_shape_paint_read(_read_chart_line(d["line"])),
        rotation_deg=d["rotation_deg"],
        flip_h=bool(d["flip_h"]),
        flip_v=bool(d["flip_v"]),
        start_connection=_read_connection(d["start_connection"]) if d["has_start_connection"] else None,
        end_connection=_read_connection(d["end_connection"]) if d["has_end_connection"] else None,
        adjust_values=_read_adjust_values(d["adjust_values"], d["adjust_values_count"]),
        text_vert=None if d["text_vert"] < 0 else _enum(ShapeTextVert, d["text_vert"]),
        text_anchor=_enum_or_none(ShapeTextAnchor, d["text_anchor"]),
        text_align=_enum_or_none(ShapeTextAlign, d["text_align"]),
        text_inset_left_pt=d["text_inset_left_pt"] if d["has_text_inset_left_pt"] else None,
        text_inset_top_pt=d["text_inset_top_pt"] if d["has_text_inset_top_pt"] else None,
        text_inset_right_pt=d["text_inset_right_pt"] if d["has_text_inset_right_pt"] else None,
        text_inset_bottom_pt=d["text_inset_bottom_pt"] if d["has_text_inset_bottom_pt"] else None,
        font_size_pt=d["font_size_pt"] if d["has_font_size_pt"] else None,
        font_color=_read_drawing_color(d["font_color"]),
    )


def _shape_effective_style_from(d: Dict[str, Any]) -> ShapeEffectiveStyle:
    return ShapeEffectiveStyle(
        fill=_read_chart_fill(d["fill"]),
        line=_read_chart_line(d["line"]),
        font_scheme=_enum(FontScheme, d["font_scheme"]),
        font_color=cast(DrawingColor, _read_drawing_color(d["font_color"])),
        font_size_pt=d["font_size_pt"],
    )


def _read_connection(d: Dict[str, Any]) -> ShapeConnection:
    return ShapeConnection(object_id=d["object_id"], site_index=d["site_index"])


def _read_adjust_values(ptr: int, count: int) -> Dict[str, int]:
    """Copy the shape's adjust values out of the engine's memory, valid only until the next read."""
    if not count:
        return {}
    size = S.SHAPE_ADJUST.size
    raw = LIB.read_bytes(ptr, size * count)
    out: Dict[str, int] = {}
    for i in range(count):
        a = S.SHAPE_ADJUST.unpack_from(raw, i * size)
        out[LIB.read_cstr(a["name"])] = a["value"]
    return out


def _slicer_from(d: Dict[str, Any]) -> SlicerProperties:
    return SlicerProperties(
        object_id=d["object_id"],
        caption=LIB.read_cstr(d["caption"]),
        cache_name=LIB.read_cstr(d["cache_name"]),
        table_name=LIB.read_cstr(d["table_name"]),
        column_name=LIB.read_cstr(d["column_name"]),
        style_name=_opt_cstr(d["style_name"]),
        column_count=d["column_count"],
        row_height_pt=d["row_height_pt"],
        sort_order=_enum(SlicerSortOrder, d["sort_order"]),
        cross_filter=_enum(SlicerCrossFilter, d["cross_filter"]),
    )
