"""The cell-value records: ``Value``, ``ErrorCode`` with its generated display-name table, ``ExcelError``,
``ExcelPicture``, and the ``NativeValue`` alias they make up.

``_workbook`` re-exports each name, so ``formulon._workbook.<Name>`` keeps resolving.
"""

from __future__ import annotations

import numbers
import struct
from dataclasses import dataclass
from enum import IntEnum
from typing import List, Optional, Tuple, Union, cast

from ._c import LIB, ValueKind, _argument_message, _sint, _uint, fm_value_t_size


@dataclass(frozen=True)
class ExcelError:
    """An Excel cell error such as ``#DIV/0!``.

    Native reads return one for an error value, and :meth:`Sheet.set_value`
    stores one as a cell error. Its string form is the en-US display literal.
    """

    #: The error, an ``ErrorCode`` value.
    code: ErrorCode

    def __post_init__(self) -> None:
        if isinstance(self.code, bool):
            raise TypeError("ExcelError.code must be an ErrorCode")
        object.__setattr__(self, "code", ErrorCode(_sint(self.code, "code")))

    def __str__(self) -> str:
        return self.code.display_name


@dataclass(frozen=True)
class ExcelPicture:
    """A picture value, as a cell or formula result holds it.

    Read its image and alt text with :meth:`Workbook.get_cell_picture`; :meth:`Sheet.set_value` places it in a
    cell. Its string form is ``[picture]``. The id names a picture of the workbook that returned it; an id from
    another workbook is not detected.
    """

    #: The picture's id in the workbook that returned it.
    picture_id: int

    def __post_init__(self) -> None:
        object.__setattr__(self, "picture_id", _uint(cast(int, self.picture_id), "picture_id", role="quantity"))

    def __str__(self) -> str:
        return "[picture]"


#: A value as plain Python data: ``None`` for blank, ``float``, ``bool``,
#: ``str``, :class:`ExcelError`, :class:`ExcelPicture`, or a row-major list of
#: rows of them for an array result.
NativeValue = Union[None, float, bool, str, ExcelError, ExcelPicture, List[List["NativeValue"]]]


class ErrorCode(IntEnum):
    """Excel cell-error ordinals (mirror of ``formulon::ErrorCode``).

    These are the values carried by :attr:`Value.error_code` and accepted
    by :meth:`Sheet.set_error`.
    """

    NULL = 0
    DIV0 = 1
    VALUE = 2
    REF = 3
    NAME = 4
    NUM = 5
    NA = 6
    GETTING_DATA = 7
    SPILL = 8
    CALC = 9
    FIELD = 10
    BLOCKED = 11
    CONNECT = 12
    EXTERNAL = 13
    BUSY = 14
    PYTHON = 15
    UNKNOWN = 16

    @property
    def display_name(self) -> str:
        """The error as Excel spells it in a cell (``#DIV/0!``)."""
        return _ERROR_DISPLAY_NAMES[self.name]


# Display literal per `ErrorCode` member name, generated from `kErrorTable` in src/value.h.
# <error-display-names:begin>
_ERROR_DISPLAY_NAMES = {
    "NULL": "#NULL!",
    "DIV0": "#DIV/0!",
    "VALUE": "#VALUE!",
    "REF": "#REF!",
    "NAME": "#NAME?",
    "NUM": "#NUM!",
    "NA": "#N/A",
    "GETTING_DATA": "#GETTING_DATA",
    "SPILL": "#SPILL!",
    "CALC": "#CALC!",
    "FIELD": "#FIELD!",
    "BLOCKED": "#BLOCKED!",
    "CONNECT": "#CONNECT!",
    "EXTERNAL": "#EXTERNAL!",
    "BUSY": "#BUSY!",
    "PYTHON": "#PYTHON!",
    "UNKNOWN": "#UNKNOWN!",
}
# <error-display-names:end>


# The one payload field each kind carries; BLANK, REF and LAMBDA carry none.
_VALUE_PAYLOAD_FIELD = {
    ValueKind.NUMBER: "number",
    ValueKind.BOOL: "boolean",
    ValueKind.TEXT: "text",
    ValueKind.ERROR: "error_code",
    ValueKind.ARRAY: "array",
    ValueKind.PICTURE: "picture_id",
}


@dataclass(frozen=True)
class Value:
    """A cell or formula value tagged with its kind (the ``*_typed_*`` reads return it).

    Exactly one payload field is populated, according to ``kind``. The
    constructor enforces the invariant: ``kind`` is coerced to
    :class:`ValueKind`, a missing or extra payload raises ``ValueError`` and a
    payload of the wrong type raises ``TypeError``.
    """

    #: The ``ValueKind`` of the value; it selects which payload field is populated.
    kind: ValueKind
    #: The numeric payload; set only for the number kind.
    number: Optional[float] = None
    #: The logical payload; set only for the bool kind.
    boolean: Optional[bool] = None
    #: The text payload; set only for the text kind.
    text: Optional[str] = None
    #: The error payload, an ``ErrorCode``; set only for the error kind.
    error_code: Optional[ErrorCode] = None
    #: The rows of an array result, each a tuple of scalar values of equal length; set only for the array kind.
    array: Optional[Tuple[Tuple["Value", ...], ...]] = None
    #: The id of a picture value, read with :meth:`Workbook.get_cell_picture`; set only for the picture kind.
    picture_id: Optional[int] = None

    def __post_init__(self) -> None:
        kind = self.kind
        if not isinstance(kind, ValueKind):
            kind = ValueKind(_sint(kind, "kind"))
            object.__setattr__(self, "kind", kind)
        required = _VALUE_PAYLOAD_FIELD.get(kind)
        for name in _VALUE_PAYLOAD_FIELD.values():
            if name != required and getattr(self, name) is not None:
                raise ValueError(f"Value(kind={kind.name}) takes no {name}")
        if required is None:
            return
        payload = getattr(self, required)
        if payload is None:
            raise ValueError(f"Value(kind={kind.name}) requires {required}")
        if kind == ValueKind.NUMBER:
            if isinstance(payload, bool) or not isinstance(payload, numbers.Real):
                raise TypeError("Value.number must be a real number")
            object.__setattr__(self, "number", float(payload))
        elif kind == ValueKind.BOOL:
            if not isinstance(payload, bool):
                raise TypeError("Value.boolean must be a bool")
        elif kind == ValueKind.TEXT:
            if not isinstance(payload, str):
                raise TypeError("Value.text must be a string")
        elif kind == ValueKind.ERROR:
            object.__setattr__(self, "error_code", ErrorCode(_sint(payload, "error_code")))
        elif kind == ValueKind.PICTURE:
            object.__setattr__(self, "picture_id", _uint(cast(int, payload), "picture_id", role="quantity"))
        else:
            object.__setattr__(self, "array", _array_payload(payload))

    def __repr__(self) -> str:
        kind = self.kind
        field = _VALUE_PAYLOAD_FIELD.get(kind)
        if field is None:
            return f"Value({kind.name})"
        payload = getattr(self, field)
        if kind == ValueKind.ERROR:
            shown = payload.name
        elif kind == ValueKind.ARRAY:
            shown = f"{len(payload)}x{len(payload[0])}"
        elif kind == ValueKind.TEXT:
            shown = repr(payload if len(payload) <= 32 else payload[:32] + "...")
        else:
            shown = repr(payload)
        return f"Value({kind.name}, {shown})"

    @classmethod
    def _from_wasm(cls, ptr: int) -> "Value":
        """Decode the value struct at engine-memory offset ``ptr``.

        Layout: int32 kind | 4 pad | union (8 bytes). ARRAY / REF / LAMBDA
        carry no payload.
        """
        buf = LIB.read_bytes(ptr, fm_value_t_size)
        kind_int = struct.unpack_from("<i", buf, 0)[0]
        kind = ValueKind(kind_int)
        if kind is ValueKind.NUMBER:
            number = struct.unpack_from("<d", buf, 8)[0]
            return cls(kind=kind, number=number)
        if kind is ValueKind.BOOL:
            boolean = struct.unpack_from("<i", buf, 8)[0]
            return cls(kind=kind, boolean=bool(boolean))
        if kind is ValueKind.TEXT:
            text_ptr = struct.unpack_from("<I", buf, 8)[0]
            return cls(kind=kind, text=LIB.read_cstr(text_ptr))
        if kind is ValueKind.ERROR:
            error_code = struct.unpack_from("<i", buf, 8)[0]
            return cls(kind=kind, error_code=ErrorCode(error_code))
        if kind is ValueKind.PICTURE:
            picture_id = struct.unpack_from("<I", buf, 8)[0]
            return cls(kind=kind, picture_id=picture_id)
        # BLANK / REF / LAMBDA: no payload. A value slot never holds an array.
        return cls(kind=kind)


def _array_payload(rows: object) -> Tuple[Tuple[Value, ...], ...]:
    """``rows`` as a non-empty rectangle of scalar :class:`Value` cells, rows and cells as tuples."""
    if isinstance(rows, (str, bytes)) or not isinstance(rows, (list, tuple)):
        raise TypeError("Value.array must be a sequence of rows")
    for r, row in enumerate(rows):
        if not isinstance(row, (list, tuple)):
            raise TypeError(_argument_message(f"Value.array[{r}]", "must be a sequence of Values"))
    grid = tuple(tuple(row) for row in rows)
    if not grid or not all(grid):
        raise ValueError("Value.array must hold at least one non-empty row")
    if any(len(row) != len(grid[0]) for row in grid):
        raise ValueError("Value.array rows must all have the same length")
    for r, row in enumerate(grid):
        for c, cell in enumerate(row):
            if not isinstance(cell, Value) or cell.kind is ValueKind.ARRAY:
                raise TypeError(_argument_message(f"Value.array[{r}][{c}]", "must be a scalar Value"))
    return grid


def _folded(grid: List[List[Value]]) -> Value:
    """A 1x1 result as its one cell, any other shape as an ``ARRAY`` value."""
    if len(grid) == 1 and len(grid[0]) == 1:
        return grid[0][0]
    return Value(kind=ValueKind.ARRAY, array=tuple(tuple(row) for row in grid))
