"""Cell formats: ``Sheet.get_cell_format`` / ``Sheet.update_cell_format`` over the style records.

Loads from ``_workbook``'s tail through ``_sheet``: it reads ``UNCHANGED`` and ``Workbook`` from ``_workbook``, so it
is not a leaf module. tools/api/cell_format_cases.json pins the behaviour for the Python and JS facades alike.
``_sheet`` re-exports each name, so ``formulon._sheet.<name>`` keeps resolving.
"""

from __future__ import annotations

import dataclasses
import math
import numbers
from typing import Any, Dict, Mapping, Tuple

from . import _structs as S
from ._c import FormulonError, _argument_message, _require_bool, _require_number
from ._enums import (
    BorderStyle,
    ColorKind,
    EffectiveStyleSource,
    FillPattern,
    FontFamily,
    FontScheme,
    FontVerticalAlign,
    HorizontalAlign,
    ReadingOrder,
    UnderlineStyle,
    VerticalAlign,
)
from ._marshal import _ArgScope
from ._patch_codec import _PATCH_CLEAR, _PATCH_SET
from ._scalar_inputs import color_input
from ._status import StatusCode
from ._style_codec import _color_fields, _pack_fill
from ._style_records import Alignment, CellFormat, CellProtection, CellXf, CellXfInput, Color, Fill, GradientFill
from ._workbook import UNCHANGED, Workbook

# How each key of each group of a format patch is checked: ``(kind, nullable,
# argument)``; a nullable key takes ``None`` to clear the attribute. The keys
# are the patch type's keys and the read record's fields.
_FORMAT_FLAG = ("boolean", True, None)
_FORMAT_BOOLEAN = ("boolean", False, None)
_FORMAT_COLOR = ("color", False, None)
_FORMAT_COLOR_OR_NONE = ("color", True, None)
_FORMAT_SIDE = ("side", False, None)
_FORMAT_FIELDS: Dict[str, Dict[str, Tuple[str, bool, Any]]] = {
    "font": {
        "name": ("string", True, None),
        "size_pt": ("size", True, None),
        "bold": _FORMAT_FLAG,
        "italic": _FORMAT_FLAG,
        "strike": _FORMAT_FLAG,
        "outline": _FORMAT_FLAG,
        "shadow": _FORMAT_FLAG,
        "condense": _FORMAT_FLAG,
        "extend": _FORMAT_FLAG,
        "underline": ("enum", False, UnderlineStyle),
        "vert_align": ("enum", False, FontVerticalAlign),
        "family": ("enum", True, FontFamily),
        "charset": ("byte", True, None),
        "scheme": ("enum", False, FontScheme),
        "color": _FORMAT_COLOR_OR_NONE,
    },
    "fill": {
        "pattern": ("enum", False, FillPattern),
        "foreground": _FORMAT_COLOR,
        "background": _FORMAT_COLOR,
        "gradient": ("gradient", True, None),
    },
    "border": {
        "left": _FORMAT_SIDE,
        "right": _FORMAT_SIDE,
        "top": _FORMAT_SIDE,
        "bottom": _FORMAT_SIDE,
        "diagonal": _FORMAT_SIDE,
        "diagonal_up": _FORMAT_BOOLEAN,
        "diagonal_down": _FORMAT_BOOLEAN,
    },
    "side": {"style": ("enum", False, BorderStyle), "color": _FORMAT_COLOR},
    "alignment": {
        "horizontal": ("enum", True, HorizontalAlign),
        "vertical": ("enum", True, VerticalAlign),
        "wrap_text": _FORMAT_FLAG,
        "shrink_to_fit": _FORMAT_FLAG,
        "indent": ("byte", True, None),
        "text_rotation": ("byte", True, None),
        "reading_order": ("enum", True, ReadingOrder),
        "justify_last_line": _FORMAT_FLAG,
        "relative_indent": ("signed", True, None),
    },
    "protection": {"locked": _FORMAT_FLAG, "hidden": _FORMAT_FLAG},
}


_INT32_MAX = 0x7FFFFFFF


def _out_of_range(label: str, value: Any) -> FormulonError:
    return FormulonError(StatusCode.INVALID_ARGUMENT, _argument_message(label, "is out of range"), f"{label}={value}")


def _format_count(value: Any, label: str) -> int:
    """``value`` as a non-negative integer: ``TypeError`` for a non-number, ``ValueError`` for a fraction or negative."""
    if isinstance(value, bool) or not isinstance(value, numbers.Real):
        raise TypeError(_argument_message(label, "must be an integer"))
    if not isinstance(value, numbers.Integral) and not (math.isfinite(value) and float(value).is_integer()):
        raise TypeError(_argument_message(label, "must be an integer"))
    if value < 0:
        raise FormulonError(
            StatusCode.INVALID_ARGUMENT, _argument_message(label, "must not be negative"), f"{label}={value}"
        )
    return int(value)


def _format_color(value: Any, label: str) -> Color:
    """A ``ColorInput`` as a :class:`Color`, its ``kind`` checked against :class:`ColorKind`."""
    color = color_input(value, label)
    if _format_count(color.kind, f"{label}.kind") > max(ColorKind):
        raise _out_of_range(f"{label}.kind", color.kind)
    return color


def _format_value(spec: Tuple[str, bool, Any], value: Any, label: str) -> Any:
    """One checked key of a format patch."""
    kind, nullable, arg = spec
    if value is None:
        if nullable:
            return None
        raise TypeError(_argument_message(label, "must not be None"))
    if kind == "string":
        if not isinstance(value, str):
            raise TypeError(_argument_message(label, "must be a string"))
        return value
    if kind == "boolean":
        return _require_bool(value, label)
    if kind == "gradient":
        if not isinstance(value, GradientFill):
            raise TypeError(_argument_message(label, "must be a GradientFill"))
        return value
    if kind == "color":
        return _format_color(value, label)
    if kind == "side":
        return _format_group("side", value, label)
    if kind == "size":
        return _require_number(value, label)
    if kind == "enum":
        number = _format_count(value, label)
        if number > max(arg):
            raise _out_of_range(label, value)
        return arg(number)
    if kind == "byte":
        number = _format_count(value, label)
        if number > 255:
            raise _out_of_range(label, value)
        return number
    # signed
    if isinstance(value, bool) or not isinstance(value, numbers.Real):
        raise TypeError(_argument_message(label, "must be an integer"))
    if not isinstance(value, numbers.Integral) and not (math.isfinite(value) and float(value).is_integer()):
        raise TypeError(_argument_message(label, "must be an integer"))
    if value > _INT32_MAX or value < -_INT32_MAX - 1:
        raise _out_of_range(label, value)
    return int(value)


def _format_group(group: str, value: Any, label: str) -> Dict[str, Any]:
    """One group of a format patch, checked: a patch mapping or the read record of that group."""
    if dataclasses.is_dataclass(value) and not isinstance(value, type):
        items = {f.name: getattr(value, f.name) for f in dataclasses.fields(value)}
    elif isinstance(value, Mapping):
        items = dict(value)
    else:
        raise TypeError(_argument_message(label, "must be an object"))
    fields = _FORMAT_FIELDS[group]
    out: Dict[str, Any] = {}
    for key, item in items.items():
        if key not in fields:
            raise TypeError(_argument_message(label, f"has no field {key}"))
        out[key] = _format_value(fields[key], item, f"{label}.{key}")
    return out


def _check_cell_format_patch(given: Dict[str, Any]) -> Dict[str, Any]:
    """Every given argument of :meth:`Sheet.update_cell_format`, checked before anything is written."""
    out: Dict[str, Any] = {}
    for key, value in given.items():
        if value is UNCHANGED:
            continue
        if key == "number_format":
            if not isinstance(value, str):
                raise TypeError(_argument_message("number_format", "must be a string"))
            if value == "":
                raise FormulonError(
                    StatusCode.INVALID_ARGUMENT,
                    _argument_message("number_format", "must not be empty"),
                    "number_format=",
                )
            out[key] = value
        else:
            out[key] = _format_group(key, value, key)
    return out


def _op_value(values: Dict[str, object], key: str, value: Any, pack: Any) -> None:
    """Set ``<key>_op`` and ``<key>`` of a patch struct: ``None`` clears, anything else sets ``pack(value)``."""
    if value is None:
        values[key + "_op"] = _PATCH_CLEAR
    else:
        values[key + "_op"] = _PATCH_SET
        values[key] = pack(value)


def _font_patch_values(font: Dict[str, Any], scope: _ArgScope) -> Dict[str, object]:
    """The ``fm_font_patch_t`` fields of a checked font patch."""
    values: Dict[str, object] = {}
    for key, value in font.items():
        if key == "name":
            _op_value(values, key, value, lambda text: scope.cstr(text, path=f"font.{key}"))
        elif key == "size_pt":
            _op_value(values, key, value, float)
        elif key in ("family", "charset"):
            _op_value(values, key, value, int)
        elif key == "color":
            _op_value(values, key, value, lambda color: _color_fields(color, "font.color"))
        elif key in ("underline", "vert_align", "scheme"):
            values[key + "_op"] = _PATCH_SET
            values[key] = int(value)
        else:
            _op_value(values, key, value, int)
    return values


def _fill_patch_values(fill: Dict[str, Any], scope: _ArgScope) -> Dict[str, object]:
    """The ``fm_fill_patch_t`` fields of a checked fill patch."""
    values: Dict[str, object] = {}
    for key, value in fill.items():
        if key == "gradient":

            def pack_gradient(gradient: GradientFill) -> int:
                ptr = scope.struct(S.FILL_RECORD)
                _pack_fill(ptr, Fill(gradient=gradient), scope, "fill")
                return ptr

            _op_value(values, key, value, pack_gradient)
        elif key == "pattern":
            values["pattern_op"] = _PATCH_SET
            values["pattern"] = int(value)
        else:
            values[key + "_op"] = _PATCH_SET
            values[key] = _color_fields(value, f"fill.{key}")
    return values


def _border_patch_values(border: Dict[str, Any]) -> Dict[str, object]:
    """The ``fm_border_patch_t`` fields of a checked border patch."""
    values: Dict[str, object] = {}
    for key, value in border.items():
        if key in ("diagonal_up", "diagonal_down"):
            values[key + "_op"] = _PATCH_SET
            values[key] = int(value)
            continue
        side: Dict[str, object] = {}
        for name, item in value.items():
            side[name + "_op"] = _PATCH_SET
            side[name] = int(item) if name == "style" else _color_fields(item, f"border.{key}.{name}")
        values[key] = side
    return values


def _integral_patch_values(group: Dict[str, Any]) -> Dict[str, object]:
    """The ``_op`` / value fields of a checked alignment or protection patch: a value sets, ``None`` clears."""
    values: Dict[str, object] = {}
    for key, value in group.items():
        _op_value(values, key, value, int)
    return values


def _cell_format_patch_values(patch: Dict[str, Any], scope: _ArgScope) -> Dict[str, object]:
    """The ``fm_cell_format_patch_t`` fields of a checked cell-format patch: a value sets, ``None`` clears."""
    values: Dict[str, object] = {}
    if "number_format" in patch:
        values["number_format_op"] = _PATCH_SET
        values["number_format"] = scope.cstr(patch["number_format"], path="number_format")
    if "font" in patch:
        values["font"] = _font_patch_values(patch["font"], scope)
    if "fill" in patch:
        values["fill"] = _fill_patch_values(patch["fill"], scope)
    if "border" in patch:
        values["border"] = _border_patch_values(patch["border"])
    if "alignment" in patch:
        values["alignment"] = _integral_patch_values(patch["alignment"])
    if "protection" in patch:
        values["protection"] = _integral_patch_values(patch["protection"])
    return values


_BUILTIN_DATE_NUM_FMT_IDS = {"m/d/yyyy": 14, "m/d/yyyy h:mm": 22, "h:mm:ss": 21}


def _num_fmt_xf(xf: CellXf, num_fmt_id: int) -> CellXfInput:
    """``xf`` with the number format ``num_fmt_id`` (apply flag set), as the :class:`CellXfInput` of the new record."""
    fields = {f.name: getattr(xf, f.name) for f in dataclasses.fields(CellXfInput)}
    fields.update(num_fmt_id=num_fmt_id, apply_number_format=True)
    return CellXfInput(**fields)


def _cell_format_of(workbook: Workbook, xf: CellXf, source: EffectiveStyleSource) -> CellFormat:
    """The :class:`CellFormat` of the cell XF record ``xf``, found at ``source``."""
    code = None if xf.num_fmt_id == 0 else workbook.ooxml.get_number_format(xf.num_fmt_id)
    return CellFormat(
        source=source,
        number_format="General" if code is None else code,
        font=workbook.ooxml.get_font(xf.font_index),
        fill=workbook.ooxml.get_fill(xf.fill_index),
        border=workbook.ooxml.get_border(xf.border_index),
        alignment=Alignment() if xf.alignment is None else xf.alignment,
        protection=CellProtection() if xf.protection is None else xf.protection,
    )
