"""Cell values: a cell input mapped to its setter, to a :class:`Value`, and to a packed ``fm_cell_entry_t``.

``_sheet`` re-exports each name, so ``formulon._sheet.<name>`` keeps resolving.
"""

from __future__ import annotations

import datetime
import decimal
import math
import numbers
import struct
from typing import Any, Optional, Sequence, Tuple

from . import _structs as S
from ._c import FormulonError, ValueKind, _argument_message, _non_finite_text, _sint, _uint, fm_value_t_size
from ._cell_records import RangeCell
from ._marshal import _ArgScope
from ._scalar_inputs import date_serial
from ._status import StatusCode
from ._value_codec import to_native
from ._value_records import ExcelError, ExcelPicture, Value


def _is_array(value: Any) -> bool:
    """Whether ``value`` is a sequence the bindings take as an array: a ``str`` or ``bytes`` is not."""
    return isinstance(value, Sequence) and not isinstance(value, (str, bytes))


def _require_finite_value(value: Value) -> None:
    """Refuse a NaN or infinite number payload of a :class:`Value` passed as the ``value`` argument."""
    if value.kind == ValueKind.NUMBER and not math.isfinite(value.number):
        raise FormulonError(
            StatusCode.INVALID_ARGUMENT,
            _argument_message("value", "must be finite"),
            f"value={_non_finite_text(value.number)}",
        )


def _cell_input(value: Any, path: str = "value") -> Tuple[str, Tuple[Any, ...]]:
    """The setter :meth:`Sheet.set_value` calls for ``value`` and the arguments after the cell.

    ``path`` names the value in a refusal.

    Raises:
      TypeError: for a type no cell holds (a ``timedelta`` included), or a
        :class:`Value` of kind ``ARRAY``, ``REF`` or ``LAMBDA``.
      ValueError: for an integer too large to convert to a float, or a
        ``datetime`` / ``time`` carrying a time zone.
      InvalidArgumentError: for a NaN or infinite number.
    """
    if isinstance(value, Value):
        kind = value.kind
        if kind is ValueKind.BLANK:
            return "set_blank", ()
        if kind is ValueKind.NUMBER:
            value = value.number
        elif kind is ValueKind.BOOL:
            return "set_bool", (value.boolean,)
        elif kind is ValueKind.TEXT:
            return "set_text", (value.text,)
        elif kind is ValueKind.ERROR:
            return "set_error", (value.error_code,)
        elif kind is ValueKind.PICTURE:
            return "_set_picture", (value.picture_id,)
        else:
            raise TypeError(_argument_message(path, f"of kind {kind.name} cannot be stored in a cell"))
    if value is None:
        return "set_blank", ()
    if isinstance(value, bool):
        return "set_bool", (value,)
    if isinstance(value, decimal.Decimal):
        value = float(value)
    if isinstance(value, numbers.Real):
        try:
            number = float(value)
        except OverflowError as exc:
            raise ValueError(_argument_message(path, "is too large")) from exc
        if not math.isfinite(number):
            raise FormulonError(
                StatusCode.INVALID_ARGUMENT,
                _argument_message(path, "must be finite"),
                f"{path}={_non_finite_text(number)}",
            )
        return "set_number", (number,)
    if isinstance(value, str):
        return ("set_formula" if value.startswith("=") else "set_text"), (value,)
    if isinstance(value, ExcelError):
        return "set_error", (value.code,)
    if isinstance(value, ExcelPicture):
        return "_set_picture", (value.picture_id,)
    if isinstance(value, (datetime.date, datetime.time)):
        if getattr(value, "tzinfo", None) is not None:
            raise ValueError(_argument_message(path, f"must be a naive {type(value).__name__}"))
        return "_set_date", (value,)
    raise TypeError(_argument_message(path, "must be a cell value"))


def _value_of_input(value: Any, *, date1904: bool, path: str = "value") -> Value:
    """A :class:`Value` of any :data:`CellValueInput`; a ``str`` is text, a date its serial.

    ``path`` names ``value`` in a refusal.

    Raises:
      TypeError: for a type no cell holds.
    """
    if isinstance(value, Value):
        return value
    setter, payload = _cell_input(value, path)
    if setter == "set_blank":
        return Value(kind=ValueKind.BLANK)
    if setter == "set_bool":
        return Value(kind=ValueKind.BOOL, boolean=payload[0])
    if setter == "set_error":
        return Value(kind=ValueKind.ERROR, error_code=payload[0])
    if setter == "_set_picture":
        return Value(kind=ValueKind.PICTURE, picture_id=payload[0])
    if setter == "_set_date":
        return Value(kind=ValueKind.NUMBER, number=date_serial(payload[0], date1904=date1904)[0])
    if setter == "set_number":
        return Value(kind=ValueKind.NUMBER, number=payload[0])
    return Value(kind=ValueKind.TEXT, text=value)


def _range_cell(row: int, col: int, formula: Optional[str], value: Value) -> RangeCell:
    return RangeCell(row=row, col=col, formula=formula, value=to_native(value), kind=value.kind)


# ``fm_cell_date_format_t`` of each en-US date format code ``date_serial`` returns.
_CELL_DATE_FORMATS = {"m/d/yyyy": 1, "m/d/yyyy h:mm": 2, "h:mm:ss": 3}


def _pack_cell_entry(setter: str, payload: Tuple[Any, ...], scope: _ArgScope, *, date1904: bool) -> bytes:
    """The 32-byte ``fm_cell_entry_t`` for one :func:`_cell_input` result; buffers are allocated through ``scope``."""
    formula = 0
    kind = ValueKind.BLANK
    data = b"\x00" * 8
    date_format = 0
    if setter == "set_formula":
        formula = scope.cstr(payload[0], path="formula")
    elif setter == "set_number":
        kind, data = ValueKind.NUMBER, struct.pack("<d", payload[0])
    elif setter == "_set_date":
        serial, code = date_serial(payload[0], date1904=date1904)
        kind, data = ValueKind.NUMBER, struct.pack("<d", serial)
        date_format = _CELL_DATE_FORMATS[code]
    elif setter == "set_bool":
        kind, data = ValueKind.BOOL, struct.pack("<i4x", 1 if payload[0] else 0)
    elif setter == "set_text":
        kind, data = ValueKind.TEXT, struct.pack("<I4x", scope.cstr(payload[0], path="value"))
    elif setter == "set_error":
        kind, data = ValueKind.ERROR, struct.pack("<i4x", _sint(payload[0], "error"))
    elif setter == "_set_picture":
        kind, data = ValueKind.PICTURE, struct.pack("<I4x", _uint(payload[0], "value.picture_id", role="quantity"))
    raw = S.CELL_ENTRY.blank()
    S.CELL_ENTRY.pack_into(raw, 0, {"formula": formula, "date_format": date_format})
    value_at = S.CELL_ENTRY.offsets["value"][1]
    raw[value_at : value_at + fm_value_t_size] = struct.pack("<i4x8s", kind, data)
    return bytes(raw)


def _with_cell_context(exc: FormulonError, row: int, col: int) -> FormulonError:
    """``exc`` with ``row=`` / ``col=`` naming the failing cell in its context, unless it names one already."""
    if "row=" not in exc.context:
        exc.context = f"{exc.context} row={row} col={col}".strip()
        exc.args = (f"{exc.message} [{exc.context}]",)
    return exc
