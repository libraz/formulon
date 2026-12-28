"""Argument marshalling shared by every engine call: the argument scope, status checks, scalar and buffer readers.

``_workbook`` re-exports each name, so ``formulon._workbook.<name>`` keeps resolving.
"""

from __future__ import annotations

import dataclasses
import math
import numbers
import re
import struct
from typing import Any, Dict, List, Optional, Sequence

from . import _handle_tables
from . import _structs as S
from ._c import (
    LIB,
    FormulonError,
    _argument_message,
    _non_finite_text,
    _public_call,
    _require_optional_bool,
    _require_sequence,
    _sint,
    _uint,
    fm_value_t_size,
)
from ._coordinates import CellRect
from ._status import StatusCode

# C field names a record publishes under another name; the generated table lists the others.
_C_FIELD_RENAMES = _handle_tables.C_FIELD_NAMES
# The C keys of an object id, published under the argument's name by a call that takes the object as its ref.
_C_ID_KEYS = frozenset(("id", "group_id"))
_PATH_TOKEN = re.compile(r"[a-z_][a-z0-9_]*(?:\.[a-z_][a-z0-9_]*|\[\d+\])*")
_IDENTIFIER = re.compile(r"[a-z_][a-z0-9_]*")
# The two places an error context holds a C path: a ``field=<path>`` value and a leading ``<path>=<value>`` key.
_CONTEXT_FIELD = re.compile(r'^((?:[a-z_]+=[^\s"]+ )*field=)([^\s="]+)')
_CONTEXT_KEY = re.compile(r'^(?!field=)[^\s="]+(?==)')
# C record parameters a call may publish under another name.
_C_RECORD_ROOTS = frozenset(
    (
        "batch",
        "brk",
        "group",
        "hl",
        "in",
        "merge",
        "name",
        "now",
        "options",
        "opts",
        "overrides",
        "range",
        "record",
        "rect",
        "spec",
        "v",
        "value",
    )
)


def _relabel_engine_error(error: FormulonError) -> FormulonError:
    """Label an engine error with the public call: ``<Class.method> <message>``.

    When the message's first token is a C path naming one of the call's arguments (a parameter, ``sheet_index``
    naming ``sheet``, a field of the call's one record argument, or a renamed C field), that token becomes the
    public path; a message that leads with any other word keeps its wording. The C paths in the context are
    spelled the same way.
    """
    label, frame = _public_call()
    if frame is None:
        return error
    code = frame.f_code
    first = 1 if code.co_varnames[:1] in (("self",), ("cls",)) else 0
    names = code.co_varnames[first : code.co_argcount + code.co_kwonlyargcount]
    path, _, rest = error.message.partition(" ")
    public = _public_argument_path(path, names, frame.f_locals) if rest else None
    error.message = f"{label} {public} {rest}" if public is not None else f"{label} {error.message}"
    error.args = (error.message,)
    error.context = _relabel_context(error.context, label, names, frame.f_locals)
    return error


def _public_argument_path(path: str, names: Sequence[str], frame_locals: Dict[str, Any]) -> Optional[str]:
    """The public path of ``path``, or ``None`` when it is not a C path naming one of the call's arguments."""
    return _public_path(path, names, frame_locals) if _PATH_TOKEN.fullmatch(path) else None


def _relabel_context(context: str, label: str, names: Sequence[str], frame_locals: Dict[str, Any]) -> str:
    """``context`` with its C paths spelled as public paths; everything else is kept as it is.

    A leading object-id key of a call with a ref argument (``REF_ARGS``) takes that argument's name.
    """
    ref = _handle_tables.REF_ARGS.get(label)
    if ref is not None:
        key, separator, rest = context.partition("=")
        if separator and key in _C_ID_KEYS:
            return f"{ref[1]}={rest}"

    def relabel(path: str) -> str:
        public = _public_argument_path(path, names, frame_locals)
        return path if public is None else public

    context = _CONTEXT_FIELD.sub(lambda m: m.group(1) + relabel(m.group(2)), context)
    return _CONTEXT_KEY.sub(lambda m: relabel(m.group(0)), context)


def _public_path(path: str, names: Sequence[str], frame_locals: Dict[str, Any]) -> Optional[str]:
    """The public spelling of C path ``path`` rooted at the argument it names, or ``None`` when it names none."""
    # The C `placement` nesting and value union `u` are not public members.
    path = path.replace(".placement.", ".", 1).replace(".u.", ".", 1)
    renamed = _IDENTIFIER.sub(lambda m: _C_FIELD_RENAMES.get(m.group(0), m.group(0)), path)
    c_root = _IDENTIFIER.match(path).group(0)  # type: ignore[union-attr]
    root = _IDENTIFIER.match(renamed).group(0)  # type: ignore[union-attr]
    tail = renamed[len(root) :]
    stem = root[: -len("_index")] if root.endswith("_index") else root
    for candidate in (root, stem):
        if candidate in names:
            return candidate + tail
    records = [
        n for n in names if dataclasses.is_dataclass(frame_locals.get(n)) and not isinstance(frame_locals.get(n), type)
    ]
    if len(records) == 1:
        fields = {f.name for f in dataclasses.fields(frame_locals[records[0]])}
        # A C record parameter, published under another name.
        member = _IDENTIFIER.match(tail[1:])
        if c_root in _C_RECORD_ROOTS and member is not None and member.group(0) in fields:
            return records[0] + tail
        if root in fields or c_root in _C_FIELD_RENAMES:
            return f"{records[0]}.{renamed}"
    return renamed if c_root in _C_FIELD_RENAMES else None


def _check(status: int) -> None:
    """Raise :class:`FormulonError` (or its subclass for ``status``) if ``status`` is non-zero."""
    if status != 0:
        raise _relabel_engine_error(FormulonError._from_engine(status))


def _nullable_enum(value: Optional[int], name: str) -> int:
    """The C ordinal of an enum argument whose absence is ``None``; the C ``-1`` stays internal."""
    if value is None:
        return -1
    ordinal = _sint(value, name)
    if ordinal < 0:
        raise FormulonError(
            StatusCode.INVALID_ARGUMENT,
            _argument_message(name, "must not be negative; pass None for none"),
            f"{name}={ordinal}",
        )
    return ordinal


def _tristate_default(flag: Optional[bool], path: str) -> int:  # noqa: FBT001 -- private tri-state encoder
    """Map an optional flag to ``fm_tristate_t``: ``None`` is ``DEFAULT`` (Excel's default), then ``FALSE`` / ``TRUE``.

    A value that is neither ``None`` nor a ``bool`` is a ``TypeError`` naming ``path``.
    """
    _require_optional_bool(flag, path)
    if flag is None:
        return 0
    return 2 if flag else 1


class _ArgScope:
    """Owns every engine-memory allocation made to marshal one call's arguments.

    Enter it before the first allocation; every block allocated through it,
    packers included, is freed when the ``with`` block exits, normally or by
    an exception. It is also the one place a Python string becomes a C
    string pointer: ``None`` is the null pointer and ``""`` a real empty string,
    except through :meth:`nonempty_cstr`, for a slot whose C contract reads
    an empty string as absent.
    """

    __slots__ = ("_ptrs",)

    def __init__(self) -> None:
        self._ptrs: List[int] = []

    def __enter__(self) -> "_ArgScope":
        return self

    def __exit__(self, *exc_info: object) -> None:
        ptrs, self._ptrs = self._ptrs, []
        for ptr in ptrs:
            LIB.free(ptr)

    def _take(self, size: int) -> int:
        ptr = LIB.alloc(size)
        if ptr:
            self._ptrs.append(ptr)
        return ptr

    def alloc(self, size: int) -> int:
        """Allocate ``size`` zeroed bytes; 0 when ``size`` is 0."""
        ptr = self._take(size)
        if ptr:
            LIB.write_bytes(ptr, b"\x00" * size)
        return ptr

    def out_ptr(self) -> int:
        """Allocate a zeroed 4-byte slot for an out-i32 / out-pointer."""
        return self.alloc(4)

    def out_u64(self) -> int:
        """Allocate a zeroed 8-byte slot for an out-uint64."""
        return self.alloc(8)

    def struct(self, layout: S.Struct) -> int:
        """Allocate one zeroed ``layout`` struct; a record carries its ``struct_size``."""
        ptr = self.alloc(layout.size)
        if layout.is_record:
            LIB.write_bytes(ptr, layout.blank())
        return ptr

    def struct_array(self, layout: S.Struct, count: int) -> int:
        """Allocate a zeroed contiguous array of ``count`` ``layout`` structs."""
        ptr = self.alloc(layout.size * count)
        if ptr and layout.is_record:
            LIB.write_bytes(ptr, bytes(layout.blank()) * count)
        return ptr

    def value_array(self, count: int) -> int:
        """Allocate a zeroed contiguous array of ``count`` value-struct slots."""
        return self.alloc(fm_value_t_size * count)

    def buffer(self, data: bytes) -> int:
        """Copy ``data`` into engine memory; an empty ``data`` still gets a 1-byte block, so the pointer is never 0."""
        ptr = self._take(max(len(data), 1))
        if data:
            LIB.write_bytes(ptr, data)
        return ptr

    def cstr(self, value: str, *, path: str) -> int:
        """Copy ``value`` as a NUL-terminated UTF-8 string, ``""`` included; ``path`` names it in the refusal.

        A lone surrogate is written in its 3-byte form, not replaced, so the
        engine refuses the call with a UTF-8 encoding error. A surrogate pair
        written as two code points is two lone surrogates and is refused too.
        """
        return self._cstr(value, path, "must be a string")

    def _cstr(self, value: str, path: str, constraint: str) -> int:
        """:meth:`cstr` with the refusal's ``constraint`` stated by the caller."""
        if not isinstance(value, str):
            raise TypeError(_argument_message(path, constraint))
        encoded = value.encode("utf-8", "surrogatepass")
        return self.buffer(encoded + b"\x00")

    def opt_cstr(self, value: Optional[str], *, path: str) -> int:
        """The null pointer for ``None``; otherwise :meth:`cstr`."""
        return 0 if value is None else self._cstr(value, path, "must be a string or None")

    def nonempty_cstr(self, value: Optional[str], *, path: str) -> int:
        """The null pointer for ``None`` and ``""``; otherwise :meth:`cstr`."""
        return 0 if value is None or value == "" else self._cstr(value, path, "must be a string or None")


def _read_count(fn, *args) -> int:
    """Call a ``(... , out_count*)`` ABI function and return the count."""
    with _ArgScope() as scope:
        out = scope.out_ptr()
        _check(fn(*args, out))
        return LIB.read_u32(out)


def _read_cstr_out(fn, *args) -> str:
    """Call a ``(..., out_cstr*)`` ABI function and decode its result."""
    with _ArgScope() as scope:
        out = scope.out_ptr()
        _check(fn(*args, out))
        return LIB.read_cstr(LIB.read_u32(out))


def _read_optional_cstr_out(fn, *args) -> Optional[str]:
    """Call a ``(..., out_present*, out_cstr*)`` ABI function; ``None`` when nothing is present."""
    with _ArgScope() as scope:
        present = scope.out_ptr()
        out = scope.out_ptr()
        _check(fn(*args, present, out))
        return LIB.read_cstr(LIB.read_u32(out)) if LIB.read_u32(present) else None


def _finite(value: Any, name: str) -> float:
    """``value`` as a finite ``float``; ``TypeError`` for a non-number, ``ValueError`` for an integer too large
    for a float, ``InvalidArgumentError`` for NaN / infinity."""
    if isinstance(value, bool) or not isinstance(value, numbers.Real):
        raise TypeError(_argument_message(name, "must be a number"))
    try:
        x = float(value)
    except OverflowError as exc:
        raise ValueError(_argument_message(name, "is too large")) from exc
    if not math.isfinite(x):
        raise FormulonError(
            StatusCode.INVALID_ARGUMENT, _argument_message(name, "must be finite"), f"{name}={_non_finite_text(x)}"
        )
    return x


def _tri(value: int) -> Optional[bool]:
    """Decode a chart tri-state (absent / false / true)."""
    return None if value == S.TRISTATE_DEFAULT else S.tristate_flag(value)


def _opt_cstr(ptr: int) -> Optional[str]:
    return LIB.read_cstr(ptr) if ptr else None


def _read_struct(fn, layout: S.Struct, *args) -> Dict[str, object]:
    """Call a ``(..., out_struct*)`` ABI function and decode the struct it fills."""
    with _ArgScope() as scope:
        ptr = scope.struct(layout)
        _check(fn(*args, ptr))
        return layout.unpack(LIB, ptr)


def _id_array(values: Sequence[int], name: str, scope: _ArgScope) -> int:
    """Allocate ``values`` as a ``uint32_t`` array (0 when empty); a refusal names ``name`` or ``name[i]``."""
    _require_sequence(values, name)
    if not values:
        return 0
    ptr = scope.alloc(4 * len(values))
    LIB.write_bytes(ptr, struct.pack(f"<{len(values)}I", *(_uint(v, f"{name}[{i}]") for i, v in enumerate(values))))
    return ptr


def _read_owned_buffer(fn, *args) -> bytes:
    """Call a save-style ABI function and copy its owned byte buffer."""
    with _ArgScope() as scope:
        data_ptr = 0
        try:
            out_ptr_ptr = scope.out_ptr()
            out_len_ptr = scope.out_ptr()
            _check(fn(*args, out_ptr_ptr, out_len_ptr))
            data_ptr = LIB.read_u32(out_ptr_ptr)
            data_len = LIB.read_u32(out_len_ptr)
            if data_len == 0 or data_ptr == 0:
                return b""
            return LIB.read_bytes(data_ptr, data_len)
        finally:
            if data_ptr:
                LIB.fm_buffer_destroy(data_ptr)


def _pack_cell_rect_array(ranges: Sequence[CellRect], scope: _ArgScope, path: str, *, indexed: bool = True) -> int:
    """Pack a list of ``CellRect`` into a contiguous engine-memory array.

    Returns the array pointer (0 when empty), allocated through ``scope``. A refusal names ``path[i]``, or
    ``path`` itself when ``indexed`` is false (one rectangle given as a single argument).
    """
    if not ranges:
        return 0
    size = S.CELL_RECT.size
    ptr = scope.alloc(size * len(ranges))
    for i, r in enumerate(ranges):
        _pack_cell_rect_at(ptr + i * size, r, f"{path}[{i}]" if indexed else path)
    return ptr


def _decode_cell_rect_array(ptr: int, count: int) -> List[CellRect]:
    """Decode the ``count`` contiguous cell rect structs at ``ptr``."""
    size = S.CELL_RECT.size
    return [_decode_cell_rect_at(ptr + i * size) for i in range(count)]


def _require_cell_rect(r: object, path: str) -> CellRect:
    if not isinstance(r, CellRect):
        raise TypeError(_argument_message(path, "must be a CellRect"))
    return r


def _cell_rect_fields(r: CellRect, path: str) -> Dict[str, int]:
    """The cell rect struct field values of ``r``, named ``path`` in a refusal; anything but a :class:`CellRect` is a
    ``TypeError``.
    """
    r = _require_cell_rect(r, path)
    return {
        "first_row": _uint(r.first_row, f"{path}.first_row", role="coordinate"),
        "first_col": _uint(r.first_col, f"{path}.first_col", role="coordinate"),
        "last_row": _uint(r.last_row, f"{path}.last_row", role="coordinate"),
        "last_col": _uint(r.last_col, f"{path}.last_col", role="coordinate"),
    }


def _cell_rect_from(d: Dict[str, int]) -> CellRect:
    return CellRect(d["first_row"], d["first_col"], d["last_row"], d["last_col"])


def _pack_cell_rect_at(ptr: int, r: CellRect, path: str) -> None:
    r = _require_cell_rect(r, path)
    S.CELL_RECT.pack(
        LIB,
        ptr,
        {
            "first_row": _uint(r.first_row, f"{path}.first_row", role="coordinate"),
            "first_col": _uint(r.first_col, f"{path}.first_col", role="coordinate"),
            "last_row": _uint(r.last_row, f"{path}.last_row", role="coordinate"),
            "last_col": _uint(r.last_col, f"{path}.last_col", role="coordinate"),
        },
    )


def _decode_cell_rect_at(ptr: int) -> CellRect:
    return _cell_rect_from(S.CELL_RECT.unpack(LIB, ptr))
