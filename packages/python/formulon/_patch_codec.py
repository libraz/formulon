"""Patch codecs: the set/clear field markers, key checks and the encoders that turn a patch mapping into engine fields.

``_workbook`` re-exports each name, so ``formulon._workbook.<name>`` keeps resolving.
"""

from __future__ import annotations

from typing import Dict, Mapping, Sequence, Union

from ._c import (
    FormulonError,
    _argument_message,
    _refuse_none_keys,
    _require_bool,
    _require_number,
    _require_record,
    _sint,
    _uint,
)
from ._chart_records import ChartTitle
from ._enums import ChartTitleKind
from ._marshal import _ArgScope
from ._paint_codec import _drawing_color_fields, _line_end_fields
from ._scalar_inputs import color_input
from ._status import StatusCode
from ._style_codec import _color_fields
from ._table_records import TableColumn, TableColumnPatch


def _encode_clearable_patch(
    spec: Sequence, clearable: Sequence[str], patch: Mapping, path: str, scope: _ArgScope, extra: Sequence[str] = ()
) -> Dict[str, object]:
    """Encode a flat patch: a key left out keeps, ``None`` clears a ``clearable`` key, else is a ``TypeError``.

    ``extra`` names the keys the caller encodes itself; their ``None`` is the caller's to judge.
    """
    _refuse_none_keys(patch, (*clearable, *extra), path)
    return _encode_patch(spec, patch, extra, scope, path)


# `fm_patch_op_t`: a zeroed patch field keeps, so only CLEAR and SET are written.
_PATCH_CLEAR = 1
_PATCH_SET = 2


def _title_fields(title: Union[str, ChartTitle], scope: _ArgScope, path: str) -> Dict[str, object]:
    """Encode a title given as its text or as a :class:`ChartTitle`; ``path`` names it in a refusal."""
    if isinstance(title, ChartTitle):
        _require_record(title, ChartTitle, path, "ChartTitle")
        if title.kind == ChartTitleKind.TEXT and title.text is None:
            raise FormulonError(
                StatusCode.INVALID_ARGUMENT,
                _argument_message(f"{path}.text", "is required when kind is TEXT"),
                f"field={path}.text",
            )
        return {
            "kind": _sint(title.kind, f"{path}.kind"),
            "text": scope.opt_cstr(title.text, path=f"{path}.text"),
            "formula": scope.opt_cstr(title.formula, path=f"{path}.formula"),
        }
    return {"kind": 1, "text": scope.cstr(title, path=path)}


def _patch_scalar(kind: str, value, key: str, scope: _ArgScope, path: str = ""):
    if path:
        key = f"{path}.{key}"
    if kind == "u32":
        return _uint(value, key)
    if kind == "color":
        return _color_fields(color_input(value, key), key)
    if kind == "drawing_color":
        return _drawing_color_fields(value, key, scope)
    if kind == "line_end":
        return _line_end_fields(value, key)
    if kind == "i32":
        return _sint(value, key)
    if kind == "bool":
        return _require_bool(value, key)
    if kind == "f64":
        return _require_number(value, key, finite=False)
    if kind == "title":
        return _title_fields(value, scope, key)
    return scope.cstr(value, path=key)


def _check_patch_keys(patch: Mapping, spec: Sequence, extra: Sequence[str], path: str = "") -> None:
    unknown = set(patch) - {key for key, _, _ in spec} - set(extra)
    if unknown:
        assert path
        field = sorted(unknown)[0]
        raise TypeError(_argument_message(path, f"has no field {field}"))


def _encode_patch(
    spec: Sequence, patch: Mapping, extra: Sequence[str], scope: _ArgScope, path: str = ""
) -> Dict[str, object]:
    """Encode the ``(op, value)`` pair of every ``spec`` key present in ``patch``.

    An absent key stays zero (keep), ``None`` writes the clear op and any other
    value the set op beside it. A non-empty ``path`` names the patch (an element of an array
    argument) in the messages of its refusals.
    """
    _check_patch_keys(patch, spec, extra, path)
    out: Dict[str, object] = {}
    for key, field_name, kind in spec:
        if key not in patch:
            continue
        value = patch[key]
        op_field = field_name + "_op"
        if value is None:
            out[op_field] = _PATCH_CLEAR
        else:
            out[op_field] = _PATCH_SET
            out[field_name] = _patch_scalar(kind, value, key, scope, path)
    return out


_TABLE_COLUMN_PATCH_SPEC = (
    ("totals_row_function", "totals_row_function", "i32"),
    ("totals_row_label", "totals_row_label", "str"),
    ("totals_row_formula", "totals_row_formula", "str"),
    ("calculated_formula", "calculated_formula", "str"),
)


def _encode_table_column_patch(
    entry: Union[TableColumnPatch, TableColumn], scope: _ArgScope, index: int
) -> Dict[str, object]:
    """Encode element ``index`` of ``Table.update``'s ``columns``: a patch mapping, or a read :class:`TableColumn`."""
    if isinstance(entry, TableColumn):
        entry = {key: getattr(entry, key) for key, _, _ in _TABLE_COLUMN_PATCH_SPEC}
    elif not isinstance(entry, Mapping):
        raise TypeError(_argument_message("columns", "must be a sequence of TableColumnPatch"))
    return _encode_patch(_TABLE_COLUMN_PATCH_SPEC, entry, ("name",), scope, f"columns[{index}]")


def _encode_optional_patch(
    out: Dict[str, object], key: str, patch: Mapping, encode, scope: _ArgScope, path: str = ""
) -> None:
    """Encode a nested patch that ``None`` removes (``<key>_op`` beside the nested struct); ``path`` prefixes ``key``."""
    if key not in patch:
        return
    if patch[key] is None:
        out[key + "_op"] = _PATCH_CLEAR
    else:
        out[key + "_op"] = _PATCH_SET
        out[key] = encode(patch[key], scope, f"{path}.{key}" if path else key)
