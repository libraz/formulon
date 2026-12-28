"""AutoFilter codecs: filter columns, sort conditions and the whole AutoFilter record, packed for the engine and
decoded from it.

``_workbook`` re-exports each name, so ``formulon._workbook.<name>`` keeps resolving.
"""

from __future__ import annotations

import struct
from typing import Dict, List

from . import _structs as S
from ._auto_filter_records import (
    AutoFilter,
    AutoFilterColumn,
    AutoFilterCondition,
    AutoFilterDateGroup,
    AutoFilterSortCondition,
    AutoFilterSortState,
)
from ._c import LIB, _require_bool, _require_number, _require_record, _require_sequence, _sint, _uint
from ._enums import ComparisonOperator, _enum
from ._marshal import _ArgScope, _decode_cell_rect_at, _pack_cell_rect_at

_FILTER_COLUMN_BOOLS = (
    "hidden_button",
    "show_button",
    "filter_blank",
    "custom_and",
    "top",
    "percent",
    "cell_color",
)
# (record field, C field) pairs; the C struct keeps the OOXML attribute spellings.
_FILTER_COLUMN_INTS = (
    ("kind", "kind"),
    ("dynamic_type", "dynamic_type"),
    ("icon_set", "icon_set"),
)
_FILTER_COLUMN_DOUBLES = (("top_value", "top_val"),)
# Optional members: (record field, C field, the ``has_*`` flag that states it).
_FILTER_COLUMN_OPTIONAL = (
    ("filter_value", "filter_val", "has_filter_val"),
    ("dynamic_value", "dyn_val", "has_dyn_val"),
    ("dynamic_max_value", "dyn_max_val", "has_dyn_max_val"),
    ("icon_index", "icon_index", "has_icon_index"),
)
_FILTER_COLUMN_STRINGS = (
    ("value_iso", "val_iso"),
    ("max_value_iso", "max_val_iso"),
)


def _given_or_default(record: object, name: str) -> object:
    """``record.<name>``, the field's class default when it is ``None``."""
    value = getattr(record, name)
    return getattr(type(record), name) if value is None else value


def _pack_filter_column(ptr: int, col: AutoFilterColumn, scope: _ArgScope, path: str) -> None:
    fields: Dict[str, object] = {
        "column_offset": _uint(col.column_offset, f"{path}.column_offset"),
        "has_dxf_index": 0 if col.dxf_index is None else 1,
        "dxf_index": _uint(0 if col.dxf_index is None else col.dxf_index, f"{path}.dxf_index", role="position"),
    }
    for name in _FILTER_COLUMN_BOOLS:
        fields[name] = int(_require_bool(_given_or_default(col, name), f"{path}.{name}"))
    for name, c_name in _FILTER_COLUMN_INTS:
        fields[c_name] = _sint(_given_or_default(col, name), f"{path}.{name}")
    for name, c_name in _FILTER_COLUMN_DOUBLES:
        fields[c_name] = _require_number(_given_or_default(col, name), f"{path}.{name}", finite=False)
    for name, c_name, flag in _FILTER_COLUMN_OPTIONAL:
        value = getattr(col, name)
        fields[flag] = 0 if value is None else 1
        if value is None:
            continue
        if name == "icon_index":
            fields[c_name] = _sint(value, f"{path}.{name}")
        else:
            fields[c_name] = _require_number(value, f"{path}.{name}", finite=False)
    values = () if col.values is None else col.values
    date_groups = () if col.date_groups is None else col.date_groups
    conditions = () if col.conditions is None else col.conditions
    _require_sequence(values, f"{path}.values")
    _require_sequence(date_groups, f"{path}.date_groups")
    _require_sequence(conditions, f"{path}.conditions")
    for i, condition in enumerate(conditions):
        _require_record(condition, AutoFilterCondition, f"{path}.conditions[{i}]", "AutoFilterCondition")
    for i, group in enumerate(date_groups):
        _require_record(group, AutoFilterDateGroup, f"{path}.date_groups[{i}]", "AutoFilterDateGroup")
    fields["value_count"] = _uint(len(values), "value_count")
    fields["date_group_count"] = _uint(len(date_groups), "date_group_count")
    fields["condition_count"] = _uint(len(conditions), "condition_count")
    S.FILTER_COLUMN.pack(LIB, ptr, fields)
    for name, c_name in _FILTER_COLUMN_STRINGS:
        S.write_str_field(
            LIB, ptr, S.FILTER_COLUMN, c_name, getattr(col, name), scope, path=f"{path}.{name}", allow_empty=True
        )
    if values:
        arr = scope.alloc(4 * len(values))
        for i, text in enumerate(values):
            text_ptr = scope.cstr(text, path=f"{path}.values[{i}]")
            LIB.write_bytes(arr + 4 * i, struct.pack("<I", text_ptr))
        LIB.write_bytes(ptr + S.FILTER_COLUMN.offsets["values"][1], struct.pack("<I", arr))
    if conditions:
        base = scope.struct_array(S.FILTER_CONDITION, len(conditions))
        for i, condition in enumerate(conditions):
            S.FILTER_CONDITION.pack(
                LIB,
                base + i * S.FILTER_CONDITION.size,
                {
                    "op": _sint(condition.operator, f"{path}.conditions[{i}].operator"),
                    "value": scope.cstr(condition.value, path=f"{path}.conditions[{i}].value"),
                },
            )
        LIB.write_bytes(ptr + S.FILTER_COLUMN.offsets["conditions"][1], struct.pack("<I", base))
    if date_groups:
        base = scope.struct_array(S.DATE_GROUP_ITEM, len(date_groups))
        for i, g in enumerate(date_groups):
            where = f"{path}.date_groups[{i}]"
            S.DATE_GROUP_ITEM.pack(
                LIB,
                base + i * S.DATE_GROUP_ITEM.size,
                {
                    "year": _sint(g.year, f"{where}.year"),
                    "month": _uint(_given_or_default(g, "month"), f"{where}.month", 16),
                    "day": _uint(_given_or_default(g, "day"), f"{where}.day", 32),
                    "hour": _uint(_given_or_default(g, "hour"), f"{where}.hour", 16),
                    "minute": _uint(_given_or_default(g, "minute"), f"{where}.minute", 16),
                    "second": _uint(_given_or_default(g, "second"), f"{where}.second", 16),
                    "grouping": _sint(_given_or_default(g, "grouping"), f"{where}.grouping"),
                },
            )
        LIB.write_bytes(ptr + S.FILTER_COLUMN.offsets["date_groups"][1], struct.pack("<I", base))


def _pack_sort_condition(ptr: int, cond: AutoFilterSortCondition, scope: _ArgScope, path: str) -> None:
    S.SORT_CONDITION.pack(
        LIB,
        ptr,
        {
            "descending": _require_bool(_given_or_default(cond, "descending"), f"{path}.descending"),
            "sort_by": _sint(_given_or_default(cond, "sort_by"), f"{path}.sort_by"),
            "dxf_index": _uint(0 if cond.dxf_index is None else cond.dxf_index, f"{path}.dxf_index", role="position"),
            "has_dxf_index": 0 if cond.dxf_index is None else 1,
            "icon_set": _sint(_given_or_default(cond, "icon_set"), f"{path}.icon_set"),
            "icon_index": _sint(0 if cond.icon_index is None else cond.icon_index, f"{path}.icon_index"),
            "has_icon_index": 0 if cond.icon_index is None else 1,
        },
    )
    _pack_cell_rect_at(ptr + S.SORT_CONDITION.offsets["ref"][1], cond.range, f"{path}.range")
    S.write_str_field(LIB, ptr, S.SORT_CONDITION, "custom_list", cond.custom_list, scope, path=f"{path}.custom_list")


def _pack_auto_filter(ptr: int, af: AutoFilter, scope: _ArgScope) -> None:
    """Fill the AutoFilter struct at ``ptr``; every nested buffer is allocated through ``scope``."""
    _require_sequence(af.columns, "filter.columns")
    S.AUTO_FILTER.pack(
        LIB,
        ptr,
        {
            "column_count": _uint(len(af.columns), "column_count"),
        },
    )
    off = S.AUTO_FILTER.offsets
    _pack_cell_rect_at(ptr + off["range"][1], af.range, "filter.range")
    if af.columns:
        base = scope.struct_array(S.FILTER_COLUMN, len(af.columns))
        for i, col in enumerate(af.columns):
            _pack_filter_column(base + i * S.FILTER_COLUMN.size, col, scope, f"filter.columns[{i}]")
        LIB.write_bytes(ptr + off["columns"][1], struct.pack("<I", base))
    sort = af.sort
    if sort is None:
        return
    _require_sequence(sort.conditions, "filter.sort.conditions")
    fields = {
        "has_sort": 1,
        "column_sort": _require_bool(_given_or_default(sort, "column_sort"), "filter.sort.column_sort"),
        "case_sensitive": _require_bool(_given_or_default(sort, "case_sensitive"), "filter.sort.case_sensitive"),
        "sort_method": _sint(_given_or_default(sort, "sort_method"), "filter.sort.sort_method"),
        "condition_count": _uint(len(sort.conditions), "condition_count"),
    }
    for name, value in fields.items():
        LIB.write_bytes(ptr + off[name][1], struct.pack("<i" if name != "condition_count" else "<I", value))
    _pack_cell_rect_at(ptr + off["sort_ref"][1], sort.range, "filter.sort.range")
    if sort.conditions:
        base = scope.struct_array(S.SORT_CONDITION, len(sort.conditions))
        for i, cond in enumerate(sort.conditions):
            _pack_sort_condition(base + i * S.SORT_CONDITION.size, cond, scope, f"filter.sort.conditions[{i}]")
        LIB.write_bytes(ptr + off["conditions"][1], struct.pack("<I", base))


def _decode_filter_column(ptr: int) -> AutoFilterColumn:
    d = S.FILTER_COLUMN.unpack(LIB, ptr)
    values: List[str] = []
    if d["value_count"]:
        raw = LIB.read_bytes(d["values"], 4 * d["value_count"])
        values = [LIB.read_cstr(p) for p in struct.unpack(f"<{d['value_count']}I", raw)]
    groups: List[AutoFilterDateGroup] = []
    for i in range(d["date_group_count"]):
        g = S.DATE_GROUP_ITEM.unpack(LIB, d["date_groups"] + i * S.DATE_GROUP_ITEM.size)
        groups.append(AutoFilterDateGroup(**g))
    kwargs: Dict[str, object] = {name: bool(d[name]) for name in _FILTER_COLUMN_BOOLS}
    kwargs.update({name: d[c_name] for name, c_name in _FILTER_COLUMN_INTS + _FILTER_COLUMN_DOUBLES})
    conditions = [
        AutoFilterCondition(operator=_enum(ComparisonOperator, c["op"]), value=LIB.read_cstr(c["value"]))
        for c in (
            S.FILTER_CONDITION.unpack(LIB, d["conditions"] + i * S.FILTER_CONDITION.size)
            for i in range(d["condition_count"])
        )
    ]
    kwargs.update({name: d[c_name] if d[flag] else None for name, c_name, flag in _FILTER_COLUMN_OPTIONAL})
    kwargs.update({name: LIB.read_optional_cstr(d[c_name]) for name, c_name in _FILTER_COLUMN_STRINGS})
    return AutoFilterColumn(
        column_offset=d["column_offset"],
        dxf_index=d["dxf_index"] if d["has_dxf_index"] else None,
        values=values,
        date_groups=groups,
        conditions=conditions,
        **kwargs,
    )  # type: ignore[arg-type]


def _decode_sort_condition(ptr: int) -> AutoFilterSortCondition:
    d = S.SORT_CONDITION.unpack(LIB, ptr)
    return AutoFilterSortCondition(
        range=_decode_cell_rect_at(ptr + S.SORT_CONDITION.offsets["ref"][1]),
        descending=bool(d["descending"]),
        sort_by=d["sort_by"],
        custom_list=LIB.read_optional_cstr(d["custom_list"]),
        dxf_index=d["dxf_index"] if d["has_dxf_index"] else None,
        icon_set=d["icon_set"],
        icon_index=d["icon_index"] if d["has_icon_index"] else None,
    )


def _decode_auto_filter(ptr: int) -> AutoFilter:
    d = S.AUTO_FILTER.unpack(LIB, ptr)
    off = S.AUTO_FILTER.offsets
    sort = None
    if d["has_sort"]:
        sort = AutoFilterSortState(
            range=_decode_cell_rect_at(ptr + off["sort_ref"][1]),
            column_sort=bool(d["column_sort"]),
            case_sensitive=bool(d["case_sensitive"]),
            sort_method=d["sort_method"],
            conditions=[
                _decode_sort_condition(d["conditions"] + i * S.SORT_CONDITION.size) for i in range(d["condition_count"])
            ],
        )
    return AutoFilter(
        range=_decode_cell_rect_at(ptr + off["range"][1]),
        columns=[_decode_filter_column(d["columns"] + i * S.FILTER_COLUMN.size) for i in range(d["column_count"])],
        sort=sort,
    )
