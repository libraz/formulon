"""Style codecs: colours, fonts, fills, borders, alignment, protection and differential formats, packed for the
engine and decoded from it.

``_workbook`` re-exports each name, so ``formulon._workbook.<name>`` keeps resolving.
"""

from __future__ import annotations

import dataclasses
from typing import Any, Dict, Mapping, Optional, Union

from . import _structs as S
from ._c import LIB, _argument_message, _require_bool, _require_number, _require_record, _require_sequence, _sint, _uint
from ._cf_records import CfMatch, CfMatchBar, CfMatchIcon
from ._enums import (
    BorderStyle,
    CfDataBarDirection,
    CfMatchKind,
    ColorKind,
    FillPattern,
    FontFamily,
    FontScheme,
    FontVerticalAlign,
    GradientType,
    HorizontalAlign,
    ReadingOrder,
    UnderlineStyle,
    VerticalAlign,
    _enum,
)
from ._marshal import _ArgScope, _tristate_default
from ._scalar_inputs import color_input
from ._style_records import (
    Alignment,
    Border,
    BorderSide,
    CellProtection,
    CellStyle,
    CellXf,
    CellXfInput,
    Color,
    ColorInput,
    Dxf,
    DxfInput,
    Fill,
    Font,
    GradientFill,
    GradientStop,
)
from ._table_records import TableStyle, TableStyleElement

_BORDER_SIDES = ("left", "right", "top", "bottom", "diagonal")


def _decode_color(ptr: int) -> Color:
    return _color_from(S.COLOR_SPEC.unpack(LIB, ptr))


def _decode_optional_color(ptr: int) -> Optional[Color]:
    """:func:`_decode_color`, ``None`` for an absent colour (``ColorKind.NONE``)."""
    return _optional_color_from(S.COLOR_SPEC.unpack(LIB, ptr))


def _color_fields(spec: Color, path: str) -> Dict[str, object]:
    """The colour-spec record fields of ``spec``; ``path`` names it in a refusal."""
    return {
        "kind": _sint(spec.kind, f"{path}.kind"),
        "argb": _uint(0 if spec.argb is None else spec.argb, f"{path}.argb"),
        "theme": _uint(0 if spec.theme is None else spec.theme, f"{path}.theme"),
        "tint": _require_number(0.0 if spec.tint is None else spec.tint, f"{path}.tint", finite=False),
        "indexed": _uint(0 if spec.indexed is None else spec.indexed, f"{path}.indexed"),
    }


def _color_from(d: Mapping[str, Any]) -> Color:
    """A :class:`Color` from decoded colour-spec record fields."""
    return Color(
        kind=_enum(ColorKind, d["kind"]), argb=d["argb"], theme=d["theme"], tint=d["tint"], indexed=d["indexed"]
    )


def _optional_color_from(d: Mapping[str, Any]) -> Optional[Color]:
    """:func:`_color_from`, ``None`` for an absent colour (``ColorKind.NONE``)."""
    return None if d["kind"] == ColorKind.NONE else _color_from(d)


def _pack_color(ptr: int, spec: ColorInput, label: str = "color") -> None:
    """Write the ``ColorInput`` ``spec`` as the colour-spec record at ``ptr``."""
    S.COLOR_SPEC.pack(LIB, ptr, _color_fields(color_input(spec, label), label))


def _pack_optional_color(ptr: int, spec: Optional[ColorInput], label: str = "color") -> None:
    """:func:`_pack_color`, with ``None`` writing the absent colour (``ColorKind.NONE``)."""
    _pack_color(ptr, Color(ColorKind.NONE) if spec is None else spec, label)


# The font toggles whose element may be absent, each paired with a ``has_<name>`` C flag.
_FONT_TOGGLES = ("bold", "italic", "strike", "outline", "shadow", "condense", "extend")


def _decode_font(ptr: int) -> Font:
    d = S.FONT_RECORD.unpack(LIB, ptr)
    color = _decode_color(ptr + S.FONT_RECORD.offsets["color"][1])
    return Font(
        name=LIB.read_optional_cstr(d["name"]),
        size_pt=d["size_pt"] if d["has_size_pt"] else None,
        **{name: bool(d[name]) if d[f"has_{name}"] else None for name in _FONT_TOGGLES},
        underline=_enum(UnderlineStyle, d["underline"]),
        vert_align=_enum(FontVerticalAlign, d["vert_align"]),
        family=_enum(FontFamily, d["family"]) if d["has_family"] else None,
        charset=d["charset"] if d["has_charset"] else None,
        scheme=_enum(FontScheme, d["scheme"]),
        color=color,
    )


def _pack_font(ptr: int, record: Font, scope: _ArgScope, path: str) -> None:
    _require_record(record, Font, path, "Font")
    fields: Dict[str, object] = {
        "size_pt": 0.0 if record.size_pt is None else _require_number(record.size_pt, f"{path}.size_pt", finite=False),
        "has_size_pt": 0 if record.size_pt is None else 1,
        "underline": _sint(UnderlineStyle.NONE if record.underline is None else record.underline, f"{path}.underline"),
        "vert_align": _sint(
            FontVerticalAlign.BASELINE if record.vert_align is None else record.vert_align, f"{path}.vert_align"
        ),
        "has_family": 0 if record.family is None else 1,
        "family": _sint(0 if record.family is None else record.family, f"{path}.family"),
        "has_charset": 0 if record.charset is None else 1,
        "charset": _sint(0 if record.charset is None else record.charset, f"{path}.charset"),
        "scheme": _sint(FontScheme.NONE if record.scheme is None else record.scheme, f"{path}.scheme"),
    }
    for name in _FONT_TOGGLES:
        value = getattr(record, name)
        fields[name] = 0 if value is None else int(_require_bool(value, f"{path}.{name}"))
        fields[f"has_{name}"] = 0 if value is None else 1
    S.FONT_RECORD.pack(LIB, ptr, fields)
    _pack_optional_color(ptr + S.FONT_RECORD.offsets["color"][1], record.color, f"{path}.color")
    S.write_str_field(LIB, ptr, S.FONT_RECORD, "name", record.name, scope, path=f"{path}.name", allow_empty=True)


def _decode_fill(ptr: int) -> Fill:
    d = S.FILL_RECORD.unpack(LIB, ptr)
    gradient = None
    if d["has_gradient"]:
        stop_size = S.GRADIENT_STOP.size
        stops = []
        for i in range(d["gradient_stop_count"]):
            stop_ptr = d["gradient_stops"] + i * stop_size
            stop = S.GRADIENT_STOP.unpack(LIB, stop_ptr)
            stop_color = _decode_color(stop_ptr + S.GRADIENT_STOP.offsets["color"][1])
            stops.append(GradientStop(position=stop["position"], color=stop_color))
        gradient = GradientFill(
            type=_enum(GradientType, d["gradient_type"]),
            angle_deg=d["gradient_angle_deg"],
            left=d["gradient_left"],
            right=d["gradient_right"],
            top=d["gradient_top"],
            bottom=d["gradient_bottom"],
            stops=stops,
        )
    return Fill(
        pattern=_enum(FillPattern, d["pattern"]),
        foreground=_decode_color(ptr + S.FILL_RECORD.offsets["foreground"][1]),
        background=_decode_color(ptr + S.FILL_RECORD.offsets["background"][1]),
        gradient=gradient,
    )


def _pack_fill(ptr: int, record: Fill, scope: _ArgScope, path: str) -> None:
    """Write ``record`` into the fill record struct at ``ptr``; the gradient
    stops are allocated through ``scope``."""
    _require_record(record, Fill, path, "Fill")
    values: Dict[str, object] = {
        "pattern": _sint(FillPattern.NONE if record.pattern is None else record.pattern, f"{path}.pattern"),
    }
    gradient = record.gradient
    if gradient is not None and not isinstance(gradient, GradientFill):
        raise TypeError(_argument_message(f"{path}.gradient", "must be a GradientFill or None"))
    stops_ptr = 0
    if gradient is not None:
        stop_size = S.GRADIENT_STOP.size
        gradient_stops = () if gradient.stops is None else gradient.stops
        _require_sequence(gradient_stops, f"{path}.gradient.stops")
        if gradient_stops:
            stops_ptr = scope.alloc(stop_size * len(gradient_stops))
            LIB.write_bytes(stops_ptr, b"\x00" * (stop_size * len(gradient_stops)))
            for i, stop in enumerate(gradient_stops):
                _require_record(stop, GradientStop, f"{path}.gradient.stops[{i}]", "GradientStop")
                stop_ptr = stops_ptr + i * stop_size
                position = 0.0 if stop.position is None else stop.position
                where = f"{path}.gradient.stops[{i}].position"
                S.GRADIENT_STOP.pack(LIB, stop_ptr, {"position": _require_number(position, where, finite=False)})
                _pack_optional_color(
                    stop_ptr + S.GRADIENT_STOP.offsets["color"][1], stop.color, f"{path}.gradient.stops[{i}].color"
                )
        geometry = {}
        for name in ("angle_deg", "left", "right", "top", "bottom"):
            value = getattr(gradient, name)
            geometry[f"gradient_{name}"] = _require_number(
                0.0 if value is None else value, f"{path}.gradient.{name}", finite=False
            )
        values.update(
            geometry,
            has_gradient=1,
            gradient_type=_sint(
                GradientType.LINEAR if gradient.type is None else gradient.type, f"{path}.gradient.type"
            ),
            gradient_stops=stops_ptr,
            gradient_stop_count=len(gradient_stops),
        )
    S.FILL_RECORD.pack(LIB, ptr, values)
    _pack_optional_color(ptr + S.FILL_RECORD.offsets["foreground"][1], record.foreground, f"{path}.foreground")
    _pack_optional_color(ptr + S.FILL_RECORD.offsets["background"][1], record.background, f"{path}.background")


def _decode_border_record(ptr: int) -> Border:
    sides: Dict[str, BorderSide] = {}
    for side in _BORDER_SIDES:
        side_ptr = ptr + S.BORDER_RECORD.offsets[side][1]
        d = S.BORDER_SIDE.unpack(LIB, side_ptr)
        side_color = _decode_color(side_ptr + S.BORDER_SIDE.offsets["color"][1])
        sides[side] = BorderSide(style=_enum(BorderStyle, d["style"]), color=side_color)
    outer = S.BORDER_RECORD.unpack(LIB, ptr)
    return Border(**sides, diagonal_up=bool(outer["diagonal_up"]), diagonal_down=bool(outer["diagonal_down"]))


def _pack_border_record(ptr: int, border: Border, path: str) -> None:
    _require_record(border, Border, path, "Border")
    S.BORDER_RECORD.pack(
        LIB,
        ptr,
        {
            "diagonal_up": _require_bool(
                False if border.diagonal_up is None else border.diagonal_up, f"{path}.diagonal_up"
            ),
            "diagonal_down": _require_bool(
                False if border.diagonal_down is None else border.diagonal_down, f"{path}.diagonal_down"
            ),
        },
    )
    for side in _BORDER_SIDES:
        spec: Optional[BorderSide] = getattr(border, side)
        if spec is None:
            spec = BorderSide()
        elif not isinstance(spec, BorderSide):
            raise TypeError(_argument_message(f"{path}.{side}", "must be a BorderSide or None"))
        side_ptr = ptr + S.BORDER_RECORD.offsets[side][1]
        style = BorderStyle.NONE if spec.style is None else spec.style
        S.BORDER_SIDE.pack(LIB, side_ptr, {"style": _sint(style, f"{path}.{side}.style")})
        _pack_optional_color(side_ptr + S.BORDER_SIDE.offsets["color"][1], spec.color, f"{path}.{side}.color")


_ALIGNMENT_ENUMS = {"horizontal": HorizontalAlign, "vertical": VerticalAlign, "reading_order": ReadingOrder}
_ALIGNMENT_FLAGS = ("wrap_text", "shrink_to_fit", "justify_last_line")


def _pack_alignment_fields(alignment: Optional[Alignment], label: str) -> Dict[str, object]:
    """The ``fm_alignment_t`` fields of an optional :class:`Alignment`; ranges are the engine's to check."""
    if alignment is None:
        return {}
    if not isinstance(alignment, Alignment):
        raise TypeError(_argument_message(label, "must be an Alignment or None"))
    fields: Dict[str, object] = {}
    for f in dataclasses.fields(Alignment):
        value = getattr(alignment, f.name)
        if value is None:
            continue
        path = f"{label}.{f.name}"
        if f.name in _ALIGNMENT_FLAGS:
            packed = int(_require_bool(value, path))
        else:
            packed = _sint(value, path)
        fields["has_" + f.name] = 1
        fields[f.name] = packed
    return fields


def _unpack_alignment_fields(d: Dict[str, Any]) -> Alignment:
    """The :class:`Alignment` of a decoded ``fm_alignment_t``: ``None`` for each attribute not stated."""
    values: Dict[str, Any] = {}
    for f in dataclasses.fields(Alignment):
        if not d["has_" + f.name]:
            continue
        raw = d[f.name]
        if f.name in _ALIGNMENT_FLAGS:
            values[f.name] = bool(raw)
        elif f.name in _ALIGNMENT_ENUMS:
            values[f.name] = _enum(_ALIGNMENT_ENUMS[f.name], raw)
        else:
            values[f.name] = raw
    return Alignment(**values)


def _pack_protection_fields(protection: Optional[CellProtection], label: str) -> Dict[str, object]:
    """The ``fm_cell_protection_t`` fields of an optional :class:`CellProtection`."""
    if protection is None:
        return {}
    if not isinstance(protection, CellProtection):
        raise TypeError(_argument_message(label, "must be a CellProtection or None"))
    fields: Dict[str, object] = {}
    for f in dataclasses.fields(CellProtection):
        value = getattr(protection, f.name)
        if value is None:
            continue
        fields["has_" + f.name] = 1
        fields[f.name] = int(_require_bool(value, f"{label}.{f.name}"))
    return fields


def _unpack_protection_fields(d: Dict[str, Any]) -> CellProtection:
    """The :class:`CellProtection` of a decoded ``fm_cell_protection_t``: ``None`` for each attribute not stated."""
    return CellProtection(**{f.name: bool(d[f.name]) for f in dataclasses.fields(CellProtection) if d["has_" + f.name]})


def _cf_match_from(d: Dict[str, Any]) -> CfMatch:
    """Build a :class:`CfMatch` from a decoded ``fm_cf_match_info_t``, keeping the members of its ``kind`` only."""
    kind = _enum(CfMatchKind, d["kind"])
    match = {"kind": kind, "priority": d["priority"]}
    if kind == CfMatchKind.DIFFERENTIAL_FORMAT:
        match["dxf_index"] = d["dxf_index"] if d["has_dxf_index"] else None
    elif kind == CfMatchKind.COLOR_SCALE:
        match["color"] = _color_from(d["color"])
    elif kind == CfMatchKind.DATA_BAR:
        match["bar"] = CfMatchBar(
            length_pct=d["bar_length_pct"],
            axis_position_pct=d["bar_axis_position_pct"],
            is_negative=bool(d["bar_is_negative"]),
            fill=_color_from(d["bar_fill"]),
            border=_optional_color_from(d["bar_border"]),
            gradient=bool(d["bar_gradient"]),
            direction=_enum(CfDataBarDirection, d["bar_direction"]),
        )
    else:
        match["icon"] = CfMatchIcon(icon_set=d["icon_set"], icon_index=d["icon_index"])
    return CfMatch(**match)  # type: ignore[arg-type]


def _cell_xf_fields(record: Union[CellXfInput, CellXf], path: str = "record") -> Dict[str, object]:
    """Project a :class:`CellXfInput` onto the cell XF struct field map.

    Shared by the direct ``<xf>`` writer and the named-style ``<xf>``
    writer, which pack the same struct, so the presence-flag defaulting
    lives in one place.
    """
    _require_record(record, (CellXfInput, CellXf), path, "CellXfInput")

    def flag(name: str) -> bool:
        value = getattr(record, name)
        return _require_bool(False if value is None else value, f"{path}.{name}")

    def apply(name: str) -> int:
        return _tristate_default(getattr(record, name), f"{path}.{name}")

    style_xf_index = 0 if record.style_xf_index is None else record.style_xf_index
    return {
        "font_index": _uint(record.font_index, f"{path}.font_index", role="position"),
        "fill_index": _uint(record.fill_index, f"{path}.fill_index", role="position"),
        "border_index": _uint(record.border_index, f"{path}.border_index", role="position"),
        "num_fmt_id": _uint(record.num_fmt_id, f"{path}.num_fmt_id"),
        "has_alignment": 1 if record.alignment is not None else 0,
        "alignment": _pack_alignment_fields(record.alignment, f"{path}.alignment"),
        "style_xf_index": _uint(style_xf_index, f"{path}.style_xf_index", role="position"),
        "apply_number_format": apply("apply_number_format"),
        "apply_font": apply("apply_font"),
        "apply_fill": apply("apply_fill"),
        "apply_border": apply("apply_border"),
        "apply_alignment": apply("apply_alignment"),
        "apply_protection": apply("apply_protection"),
        "quote_prefix": flag("quote_prefix"),
        "has_protection": 1 if record.protection is not None else 0,
        "protection": _pack_protection_fields(record.protection, f"{path}.protection"),
    }


def _cell_style_from(d: Dict[str, Any]) -> CellStyle:
    return CellStyle(
        name=LIB.read_cstr(d["name"]),
        style_xf_index=d["style_xf_index"],
        builtin_id=d["builtin_id"] if d["has_builtin_id"] else None,
        outline_level=d["outline_level"],
        hidden=bool(d["hidden"]),
        custom_builtin=bool(d["custom_builtin"]),
    )


def _table_style_from(d: Dict[str, Any]) -> TableStyle:
    elements = []
    for i in range(d["element_count"]):
        e = S.TABLE_STYLE_ELEMENT.unpack(LIB, d["elements"] + i * S.TABLE_STYLE_ELEMENT.size)
        elements.append(
            TableStyleElement(
                type=e["type"],
                size=e["size"],
                dxf_index=e["dxf_index"] if e["has_dxf_index"] else None,
            )
        )
    return TableStyle(
        name=LIB.read_cstr(d["name"]),
        pivot=S.tristate_flag(d["pivot"]),
        table=S.tristate_flag(d["table"]),
        elements=list(elements),
    )


def _pack_dxf(ptr: int, record: Union[DxfInput, Dxf], scope: _ArgScope, path: str) -> None:
    """Pack ``record`` into the ``fm_dxf_t`` at ``ptr``; ``path`` names it in a refusal."""
    S.DXF_RECORD.pack(
        LIB,
        ptr,
        {
            "has_font": 1 if record.font is not None else 0,
            "has_fill": 1 if record.fill is not None else 0,
            "has_border": 1 if record.border is not None else 0,
            "has_alignment": 1 if record.alignment is not None else 0,
            "alignment": _pack_alignment_fields(record.alignment, f"{path}.alignment"),
            "has_protection": 1 if record.protection is not None else 0,
            "protection": _pack_protection_fields(record.protection, f"{path}.protection"),
        },
    )
    offsets = S.DXF_RECORD.offsets
    for key, kind in (("font", Font), ("fill", Fill), ("border", Border)):
        part = getattr(record, key)
        if part is not None and not isinstance(part, kind):
            raise TypeError(_argument_message(f"{path}.{key}", f"must be a {kind.__name__} or None"))
    if record.font is not None:
        _pack_font(ptr + offsets["font"][1], record.font, scope, f"{path}.font")
    if record.fill is not None:
        _pack_fill(ptr + offsets["fill"][1], record.fill, scope, f"{path}.fill")
    if record.border is not None:
        _pack_border_record(ptr + offsets["border"][1], record.border, f"{path}.border")
    S.write_str_field(
        LIB,
        ptr,
        S.DXF_RECORD,
        "number_format",
        record.number_format,
        scope,
        path=f"{path}.number_format",
        allow_empty=True,
    )
