"""Pivot codecs: filter operands, the field, item and style patches, the pivot spec, date and numeric groups, and the
pivot-cache value kind, packed for the engine and decoded from it.

``_workbook`` re-exports each name, so ``formulon._workbook.<name>`` keeps resolving.
"""

from __future__ import annotations

import datetime
import math
import numbers
from typing import Dict, Mapping, Optional, Sequence, Union

from . import _structs as S
from ._c import LIB, _argument_message, _require_bool, _sint, _uint
from ._enums import PivotCalendar, PivotFilterKind
from ._marshal import _ArgScope, _finite
from ._patch_codec import _encode_clearable_patch
from ._pivot_records import PivotDateGroupInput, PivotNumericGroup, PivotNumericGroupInput
from ._value_records import ExcelError

# The C operand-kind discriminator of a pivot filter operand.
_OPERAND_NONE = -1
_OPERAND_INT = 0
_OPERAND_DOUBLE = 1
_OPERAND_TEXT = 2
_COUNT_FILTER_KINDS = (PivotFilterKind.VALUE_TOP_COUNT, PivotFilterKind.VALUE_BOTTOM_COUNT)


def _operand_fields(value: object, name: str, *, count_filter: bool) -> Dict[str, object]:
    """The ``<name>_kind`` / ``_int`` / ``_double`` / text slots one filter operand fills."""
    if value is None:
        return {name + "_kind": _OPERAND_NONE}
    if isinstance(value, str):
        return {name + "_kind": _OPERAND_TEXT, name + "_text": value}
    if isinstance(value, bool) or not isinstance(value, numbers.Real):
        raise TypeError(_argument_message(f"spec.{name}", "must be a number, a str or None"))
    if count_filter and math.isfinite(value) and value == int(value) and abs(value) < (1 << 31):
        return {name + "_kind": _OPERAND_INT, name + "_int": int(value)}
    return {name + "_kind": _OPERAND_DOUBLE, name + "_double": float(value)}


def _decode_pivot_filter_operand(d: Dict[str, object], name: str) -> Optional[Union[float, str]]:
    """One filter operand of a decoded C filter spec; ``None`` when the slot is unset."""
    kind = d[name + "_kind"]
    if kind == _OPERAND_INT:
        return float(d[name + "_int"])
    if kind == _OPERAND_DOUBLE:
        return d[name + "_double"]
    if kind == _OPERAND_TEXT:
        return LIB.read_cstr(d[name + "_text"])
    return None


_PIVOT_FIELD_PATCH_SPEC = (
    ("custom_name", "custom_name", "str"),
    ("number_format", "number_format", "str"),
    ("default_subtotal", "default_subtotal", "bool"),
    ("insert_blank_row", "insert_blank_row", "bool"),
    ("fill_down_labels", "fill_down_labels", "bool"),
    ("show_all", "show_all", "bool"),
    ("subtotal_top", "subtotal_top", "bool"),
    ("sort_order", "sort_order", "i32"),
    ("sort_by_field", "sort_by_field", "str"),
    ("show_detail", "show_detail", "bool"),
)
_PIVOT_FIELD_PATCH_CLEARABLE = ("custom_name", "number_format", "sort_by_field")
_PIVOT_ITEM_PATCH_SPEC = (
    ("visible", "visible", "bool"),
    ("show_detail", "show_detail", "bool"),
    ("caption", "caption", "str"),
)
_PIVOT_ITEM_PATCH_CLEARABLE = ("caption",)
_PIVOT_STYLE_PATCH_SPEC = (
    ("style_name", "style_name", "str"),
    ("show_row_headers", "show_row_headers", "bool"),
    ("show_column_headers", "show_column_headers", "bool"),
    ("show_row_stripes", "show_row_stripes", "bool"),
    ("show_column_stripes", "show_column_stripes", "bool"),
    ("show_last_column", "show_last_column", "bool"),
)
_PIVOT_STYLE_PATCH_CLEARABLE = ("style_name",)


def _pack_pivot_patch(
    layout: S.Struct, spec: Sequence, clearable: Sequence[str], patch: Mapping, scope: _ArgScope
) -> int:
    """Pack a pivot field, item or style patch into a fresh struct and return its pointer."""
    fields = _encode_clearable_patch(spec, clearable, patch, "", scope)
    ptr = scope.struct(layout)
    layout.pack(LIB, ptr, fields)
    return ptr


def _pack_pivot_field_patch(patch: Mapping, scope: _ArgScope) -> int:
    """An ``fm_pivot_field_patch_t`` for ``fm_sheet_update_pivot_field``."""
    return _pack_pivot_patch(S.PIVOT_FIELD_PATCH, _PIVOT_FIELD_PATCH_SPEC, _PIVOT_FIELD_PATCH_CLEARABLE, patch, scope)


def _pack_pivot_item_patch(patch: Mapping, scope: _ArgScope) -> int:
    """An ``fm_pivot_item_patch_t`` for ``fm_sheet_update_pivot_field_item``."""
    return _pack_pivot_patch(S.PIVOT_ITEM_PATCH, _PIVOT_ITEM_PATCH_SPEC, _PIVOT_ITEM_PATCH_CLEARABLE, patch, scope)


def _pack_pivot_style_options_patch(patch: Mapping, scope: _ArgScope) -> int:
    """An ``fm_pivot_style_options_patch_t`` for ``fm_sheet_update_pivot_style_options``."""
    return _pack_pivot_patch(
        S.PIVOT_STYLE_OPTIONS_PATCH,
        _PIVOT_STYLE_PATCH_SPEC,
        _PIVOT_STYLE_PATCH_CLEARABLE,
        patch,
        scope,
    )


def _pack_pivot_spec(scope: _ArgScope, name: str, cache_id: int, anchor_row: int, anchor_col: int) -> int:
    """An ``fm_pivot_spec_t`` for ``fm_sheet_add_pivot``."""
    ptr = scope.struct(S.PIVOT_SPEC)
    S.PIVOT_SPEC.pack(
        LIB,
        ptr,
        {
            "name": scope.cstr(name, path="input.name"),
            "cache_id": _uint(cache_id, "input.cache_id"),
            "anchor_row": _uint(anchor_row, "input.anchor.row", role="coordinate"),
            "anchor_col": _uint(anchor_col, "input.anchor.col", role="coordinate"),
        },
    )
    return ptr


def _pack_pivot_date_group(scope: _ArgScope, group: PivotDateGroupInput, *, date1904: bool) -> int:
    """An ``fm_pivot_date_group_t`` for ``fm_sheet_set_pivot_field_date_group``.

    ``group`` is a :class:`PivotDateGroupInput` or a :class:`PivotDateGroup` read back; ``date1904`` is the
    workbook's date system, which turns ``start`` / ``end`` into serials.
    """
    from ._inputs import civil_datetime, date_serial

    fields: Dict[str, object] = {
        "periods": _uint(group.periods, "group.periods"),
        "calendar": _sint(PivotCalendar.GREGORIAN if group.calendar is None else group.calendar, "group.calendar"),
        "interval_days": _uint(1 if group.interval_days is None else group.interval_days, "group.interval_days"),
    }
    for name, bound in (("start", group.start), ("end", group.end)):
        auto = getattr(group, "auto_" + name)
        if auto is not None:
            _require_bool(auto, "group.auto_" + name)
        if auto is False and bound is None:
            raise TypeError(_argument_message("group." + name, "is required"))
        if bound is not None and auto is not True:
            fields["auto_" + name] = 1  # fm_tristate_t FALSE
            fields[name] = float(date_serial(civil_datetime(bound, "group." + name), date1904=date1904)[0])
        else:
            fields["auto_" + name] = 2  # fm_tristate_t TRUE
    ptr = scope.struct(S.PIVOT_DATE_GROUP)
    S.PIVOT_DATE_GROUP.pack(LIB, ptr, fields)
    return ptr


def _pack_pivot_numeric_group(scope: _ArgScope, group: Union[PivotNumericGroupInput, PivotNumericGroup]) -> int:
    """An ``fm_pivot_numeric_group_t`` for ``fm_sheet_set_pivot_field_numeric_group``.

    ``group`` is a :class:`PivotNumericGroupInput` or a :class:`PivotNumericGroup` read back.
    """
    fields: Dict[str, object] = {"interval": _finite(group.interval, "group.interval")}
    for name in ("start", "end"):
        bound = getattr(group, name)
        auto = getattr(group, "auto_" + name)
        if auto is not None:
            _require_bool(auto, "group.auto_" + name)
        if auto is False and bound is None:
            raise TypeError(_argument_message("group." + name, "is required"))
        if bound is not None and auto is not True:
            fields["auto_" + name] = 1  # fm_tristate_t FALSE
            fields[name] = _finite(bound, "group." + name)
        else:
            fields["auto_" + name] = 2  # fm_tristate_t TRUE
    ptr = scope.struct(S.PIVOT_NUMERIC_GROUP)
    S.PIVOT_NUMERIC_GROUP.pack(LIB, ptr, fields)
    return ptr


#: A pivot-cache value: a number, text, a boolean, a blank (``None``) or an Excel error.
_PivotCacheValue = Union[None, float, str, bool, ExcelError, datetime.date]


def _pivot_cache_value_kind(value: object) -> str:
    """Which typed C writer stores ``value``: ``number``, ``date``, ``text``, ``bool``, ``blank`` or ``error``.

    A ``date`` or ``datetime`` is a date; a number is a number.
    """
    if value is None:
        return "blank"
    if isinstance(value, bool):
        return "bool"
    if isinstance(value, datetime.date):
        return "date"
    if isinstance(value, numbers.Real):
        return "number"
    if isinstance(value, str):
        return "text"
    if isinstance(value, ExcelError):
        return "error"
    raise TypeError(
        _argument_message("value", "must be a number, a str, a bool, None, an ExcelError, a date or a datetime")
    )
