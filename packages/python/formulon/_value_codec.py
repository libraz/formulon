"""Value codecs: a :class:`Value` written into its engine struct, and converted to plain Python data.

``_workbook`` re-exports each name, so ``formulon._workbook.<name>`` keeps resolving.
"""

from __future__ import annotations

import struct
from typing import Tuple, cast

from ._c import LIB, ValueKind, _uint
from ._marshal import _ArgScope
from ._scalar_inputs import value_input
from ._value_records import ErrorCode, ExcelError, ExcelPicture, NativeValue, Value


def to_native(value: Value) -> NativeValue:
    """Convert a tagged :class:`Value` to plain Python data (:data:`NativeValue`).

    - ``BLANK`` -> ``None``
    - ``NUMBER`` -> ``float``
    - ``BOOL`` -> ``bool``
    - ``TEXT`` -> ``str``
    - ``ERROR`` -> :class:`ExcelError` (Excel cell errors are values,
      not Python exceptions)
    - ``PICTURE`` -> :class:`ExcelPicture`
    - ``ARRAY`` -> a list of rows, each a list of the cells' native values

    Raises:
      TypeError: when ``value`` is not a :class:`Value`.
    """
    kind = value_input(value, "value").kind
    if kind is ValueKind.BLANK:
        return None
    if kind is ValueKind.NUMBER:
        return value.number
    if kind is ValueKind.BOOL:
        return value.boolean
    if kind is ValueKind.TEXT:
        return value.text
    if kind is ValueKind.ERROR:
        return ExcelError(cast(ErrorCode, value.error_code))
    if kind is ValueKind.PICTURE:
        return ExcelPicture(cast(int, value.picture_id))
    assert kind is ValueKind.ARRAY, f"a {kind.name} value never reaches a public read"
    return [[to_native(cell) for cell in row] for row in cast(Tuple[Tuple[Value, ...], ...], value.array)]


def _write_value_input(value: Value, value_ptr: int, scope: _ArgScope, *, path: str) -> None:
    """Write ``value`` (named ``path`` in a refusal) as a value struct at ``value_ptr``.

    ``value`` is a :class:`Value`, so its payload matches its
    kind. A text payload's buffer is allocated through ``scope``.
    """
    payload = b"\x00" * 8
    if value.kind == ValueKind.NUMBER:
        payload = struct.pack("<d", value.number)
    elif value.kind == ValueKind.BOOL:
        payload = struct.pack("<i", 1 if value.boolean else 0) + b"\x00" * 4
    elif value.kind == ValueKind.ERROR:
        payload = struct.pack("<i", value.error_code) + b"\x00" * 4
    elif value.kind == ValueKind.TEXT:
        payload = struct.pack("<I", scope.cstr(value.text, path=f"{path}.text")) + b"\x00" * 4
    elif value.kind == ValueKind.PICTURE:
        picture_id = _uint(cast(int, value.picture_id), f"{path}.picture_id", role="quantity")
        payload = struct.pack("<I", picture_id) + b"\x00" * 4
    LIB.write_bytes(value_ptr, struct.pack("<i", value.kind) + b"\x00" * 4 + payload)
