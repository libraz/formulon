"""Drawing paint codecs: drawing colours, chart fills and lines, and line ends, packed for the engine and decoded
from it.

``_workbook`` re-exports each name, so ``formulon._workbook.<name>`` keeps resolving.
"""

from __future__ import annotations

from typing import Any, Dict, List, Optional, Sequence, Union

from . import _structs as S
from ._c import LIB, _argument_message, _require_bool, _require_fields, _sint
from ._enums import ChartLineDash, ChartLineEndSize, ChartLineEndType, ColorResolution, _enum
from ._marshal import _ArgScope, _finite
from ._paint_records import (
    ChartFill,
    ChartLine,
    ChartLineEnd,
    ChartLineEndInput,
    ColorTransform,
    DrawingColor,
    DrawingColorInput,
)
from ._scalar_inputs import color_input
from ._style_codec import _color_fields, _optional_color_from
from ._style_records import ResolvedColor


def _drawing_color_fields(value: object, label: str, scope: _ArgScope) -> Dict[str, Any]:
    """The ``fm_drawing_color_t`` fields of a colour: a ``ColorInput``, a :class:`DrawingColor` or a
    :class:`DrawingColorInput`; ``resolved`` and ``resolved_transparency_pct`` are never written."""
    transforms: Sequence[Any] = ()
    base_label = label
    if isinstance(value, (DrawingColor, DrawingColorInput)):
        _require_fields(value, label)
        base = value.base
        base_label = label + ".base"
        transforms = () if value.transforms is None else value.transforms
    else:
        base = value
    fields: Dict[str, Any] = {"base": _color_fields(color_input(base, base_label), base_label)}
    if isinstance(transforms, (str, bytes)) or not isinstance(transforms, Sequence):
        raise TypeError(_argument_message(label + ".transforms", "must be a sequence"))
    if transforms:
        array = scope.struct_array(S.COLOR_TRANSFORM, len(transforms))
        for i, entry in enumerate(transforms):
            where = f"{label}.transforms[{i}]"
            if not isinstance(entry, ColorTransform):
                raise TypeError(_argument_message(where, "must be a ColorTransform"))
            if not isinstance(entry.name, str):
                raise TypeError(_argument_message(where + ".name", "must be a str"))
            slot: Dict[str, Any] = {"name": scope.cstr(entry.name, path=where + ".name")}
            if entry.value is not None:
                slot["has_value"] = 1
                slot["value"] = _sint(entry.value, where + ".value")
            S.COLOR_TRANSFORM.pack(LIB, array + i * S.COLOR_TRANSFORM.size, slot)
        fields["transforms"] = array
        fields["transform_count"] = len(transforms)
    return fields


def _line_end_fields(value: object, label: str) -> Dict[str, Any]:
    """The ``fm_chart_line_end_t`` fields of a :class:`ChartLineEnd` or :class:`ChartLineEndInput`."""
    if not isinstance(value, (ChartLineEnd, ChartLineEndInput)):
        raise TypeError(_argument_message(label, "must be a ChartLineEnd, a ChartLineEndInput or None"))
    _require_fields(value, label)
    fields: Dict[str, Any] = {"type": _sint(value.type, label + ".type")}
    for key in ("width", "length"):
        size = getattr(value, key)
        if size is not None:
            fields["has_" + key] = 1
            fields[key] = _sint(size, f"{label}.{key}")
    return fields


def _chart_fill_fields(fill: Optional[ChartFill], scope: _ArgScope, path: str) -> Dict[str, Any]:
    """The ``fm_chart_fill_t`` fields of ``fill``; ``None`` is the all-zero record (the style's fill), and a ``None``
    member is an omitted one."""
    if fill is None:
        return {}
    if not isinstance(fill, ChartFill):
        raise TypeError(_argument_message(path, "must be a ChartFill or None"))
    # ``other`` is a read-only flag of a read record and is ignored; ``none=None`` reads as omitted.
    fields: Dict[str, Any] = {}
    if fill.none is not None:
        fields["none"] = _require_bool(fill.none, f"{path}.none")
    if fill.color is not None:
        fields["color"] = _drawing_color_fields(fill.color, f"{path}.color", scope)
    if fill.transparency_pct is not None:
        fields["has_transparency_pct"] = 1
        fields["transparency_pct"] = _finite(fill.transparency_pct, f"{path}.transparency_pct")
    return fields


def _chart_line_fields(line: Optional[ChartLine], scope: _ArgScope, path: str) -> Dict[str, Any]:
    """The ``fm_chart_line_t`` fields of ``line``; ``None`` is the all-zero record (the style's outline), and a ``None``
    member is an omitted one."""
    if line is None:
        return {}
    if not isinstance(line, ChartLine):
        raise TypeError(_argument_message(path, "must be a ChartLine or None"))
    # ``other`` is a read-only flag of a read record and is ignored; ``none=None`` reads as omitted.
    fields: Dict[str, Any] = {}
    if line.none is not None:
        fields["none"] = _require_bool(line.none, f"{path}.none")
    if line.color is not None:
        fields["color"] = _drawing_color_fields(line.color, f"{path}.color", scope)
    if line.transparency_pct is not None:
        fields["has_transparency_pct"] = 1
        fields["transparency_pct"] = _finite(line.transparency_pct, f"{path}.transparency_pct")
    if line.width_pt is not None:
        fields["has_width_pt"] = 1
        fields["width_pt"] = _finite(line.width_pt, f"{path}.width_pt")
    if line.dash is not None:
        fields["has_dash"] = 1
        fields["dash"] = _sint(line.dash, f"{path}.dash")
    for key in ("head_end", "tail_end"):
        end = getattr(line, key)
        if end is not None:
            fields["has_" + key] = 1
            fields[key] = _line_end_fields(end, f"{path}.{key}")
    return fields


def _read_drawing_color(d: Dict[str, object]) -> Optional[DrawingColor]:
    """A :class:`DrawingColor` from a decoded ``fm_drawing_color_t``; ``None`` for the absent colour.

    The transforms are copied out of the engine's memory, which is valid only until the next read.
    """
    base = _optional_color_from(d["base"])
    if base is None:
        return None
    count = d["transform_count"]
    transforms: List[ColorTransform] = []
    if count:
        size = S.COLOR_TRANSFORM.size
        raw = LIB.read_bytes(d["transforms"], size * count)
        for i in range(count):
            t = S.COLOR_TRANSFORM.unpack_from(raw, i * size)
            transforms.append(ColorTransform(LIB.read_cstr(t["name"]), t["value"] if t["has_value"] else None))
    return DrawingColor(
        base=base,
        transforms=transforms,
        resolved=ResolvedColor(d["resolved"], ColorResolution.EXACT) if d["has_resolved"] else None,
        resolved_transparency_pct=d["resolved_transparency_pct"] if d["has_resolved_transparency_pct"] else None,
    )


def _read_line_end(d: Dict[str, object]) -> ChartLineEnd:
    return ChartLineEnd(
        type=_enum(ChartLineEndType, d["type"]),
        width=_enum(ChartLineEndSize, d["width"]) if d["has_width"] else None,
        length=_enum(ChartLineEndSize, d["length"]) if d["has_length"] else None,
    )


def _read_chart_fill(d: Dict[str, object]) -> ChartFill:
    return ChartFill(
        color=_read_drawing_color(d["color"]),
        transparency_pct=d["transparency_pct"] if d["has_transparency_pct"] else None,
        none=bool(d["none"]),
        other=bool(d["other"]),
    )


def _read_chart_line(d: Dict[str, object]) -> ChartLine:
    return ChartLine(
        color=_read_drawing_color(d["color"]),
        transparency_pct=d["transparency_pct"] if d["has_transparency_pct"] else None,
        width_pt=d["width_pt"] if d["has_width_pt"] else None,
        dash=_enum(ChartLineDash, d["dash"]) if d["has_dash"] else None,
        none=bool(d["none"]),
        other=bool(d["other"]),
        head_end=_read_line_end(d["head_end"]) if d["has_head_end"] else None,
        tail_end=_read_line_end(d["tail_end"]) if d["has_tail_end"] else None,
    )


def _shape_paint_read(record: Union[ChartFill, ChartLine]) -> Optional[Union[ChartFill, ChartLine]]:
    """``record``, or ``None`` when it states nothing (the object then draws its style's paint)."""
    stated = (
        record.none
        or record.other
        or record.color is not None
        or record.transparency_pct is not None
        or getattr(record, "width_pt", None) is not None
        or getattr(record, "dash", None) is not None
        or getattr(record, "head_end", None) is not None
        or getattr(record, "tail_end", None) is not None
    )
    return record if stated else None
