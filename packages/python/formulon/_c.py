"""Low-level WASM binding for the Formulon C ABI.

Public users should import the ``Workbook`` / ``Value`` / ``FormulonError``
symbols re-exported by the top-level :mod:`formulon` package instead.

Architecture
------------

The binding loads ``formulon_capi.wasm`` (a standalone reactor-style
WebAssembly module that exports the ``fm_*`` C ABI from
``src/c_api/formulon_c.h``) via the ``wasmtime`` runtime. A single
module instance is created lazily at first use and shared across every
:class:`formulon.Workbook` in the process; each ``Workbook`` instance
owns an opaque ``fm_workbook_t*`` (i32 in WASM) handle.

Pointers are 32-bit offsets into the WASM linear memory. Strings cross
the boundary as ``malloc``-allocated UTF-8 NUL-terminated buffers in
that memory; the caller is responsible for ``free``-ing them after the
WASM function returns. Borrowed return pointers (e.g. text from
``fm_sheet_get_value``) are read directly from WASM memory and
decoded eagerly into Python ``str`` so the result outlives any
subsequent WASM mutation.

Excel formula profiles
----------------------

New workbooks use ``win-365-en_US`` by default. The profile getter returns
one of the 28 ids
``{mac,win}-365-{ja_JP,en_US,de_DE,fr_FR,zh_CN,ko_KR,th_TH,es_ES,es_MX,pt_BR,ru_RU,zh_TW,it_IT,nl_NL}``;
the setter accepts the same ids.

The ``fm_value_t`` POD has the wasm32 layout::

    offset 0: int32  kind
    offset 4: int32  (padding for 8-byte alignment of the union)
    offset 8: union  { double number ; int32 boolean ; int32 error_code ; ptr text ; uint32 picture_id }
    total: 16 bytes

The union member is selected by ``kind``; reading any other member is
undefined per the C ABI contract.
"""

from __future__ import annotations

import dataclasses
import functools
import math
import numbers
import operator
import struct
import sys
import threading
import time
from collections.abc import Sequence
from contextlib import contextmanager
from dataclasses import dataclass
from enum import IntEnum
from pathlib import Path
from types import FrameType
from typing import Any, Callable, Dict, FrozenSet, Mapping, Optional, Tuple, Union, get_args, get_type_hints

import wasmtime

from ._status import INDEX_OUT_OF_RANGE_CODES, NOT_FOUND_CODES, StatusCode, range_class_name
from ._structs import PARSE_ERROR

__all__ = [
    "LIB",
    "FormulonError",
    "IndexOutOfRangeError",
    "FormulaSyntaxError",
    "AlreadyExistsError",
    "InvalidArgumentError",
    "InvalidFileError",
    "BindingError",
    "EvaluationError",
    "FunctionError",
    "IoError",
    "PivotError",
    "PrintError",
    "RecalcError",
    "SecurityError",
    "NotFoundError",
    "OutOfMemoryError",
    "ParseError",
    "ParseErrorCode",
    "WorkbookClosedError",
    "ValueKind",
    "decode_cstr",
    "fm_value_t_size",
]

# fm_value_t layout: int32 kind + 4 pad + 8 union = 16 bytes.
fm_value_t_size = 16


# The serializing wrappers around public methods; they are never the call a failure belongs to.
_LOCK_WRAPPERS = frozenset({"locked", "locked_generator", "locked_finalizer"})


def _public_call() -> Tuple[str, Optional[FrameType]]:
    """The public call on the stack as ``(label, frame)``.

    The frame is the outermost one inside the ``formulon`` package whose function is a method of a public handle
    class (named after ``type(self)`` / ``cls``) or a module function; the label is ``Class.method`` or
    ``formulon.function``. Runs on the error path only. No such frame gives ``("", None)``.
    """
    label = ""
    found: Optional[FrameType] = None
    seen_package = False
    frame: Optional[FrameType] = sys._getframe(1)
    while frame is not None:
        module = frame.f_globals.get("__name__", "")
        if module == "formulon" or module.startswith("formulon."):
            seen_package = True
            code = frame.f_code
            name = code.co_name
            if name and not name.startswith(("_", "<")) and name not in _LOCK_WRAPPERS:
                first = code.co_varnames[0] if code.co_argcount > 0 else ""
                if first in ("self", "cls"):
                    owner = frame.f_locals.get(first)
                    owner_type = owner if isinstance(owner, type) else type(owner)
                    if not owner_type.__name__.startswith("_"):
                        label, found = f"{owner_type.__name__}.{name}", frame
                else:
                    label, found = f"formulon.{name}", frame
        elif seen_package:
            break
        frame = frame.f_back
    return label, found


def _call_label() -> str:
    """The public call a failure belongs to: ``Class.method`` or ``formulon.function`` (empty when none)."""
    return _public_call()[0]


def _enum(cls, value: int):
    """Wrap ``value`` in ``cls``, keeping the raw integer for a member the binding does not know."""
    try:
        return cls(value)
    except ValueError:
        return value


def _argument_message(path: str, constraint: str) -> str:
    """``<Class>.<method> <path> <constraint>`` for the public call on the stack; the call is omitted when none."""
    assert path
    return " ".join(part for part in (_call_label(), path, constraint) if part)


def _member_context(path: str, value: object) -> str:
    """The context naming the member at ``path``: caller text is quoted verbatim, a number is bare, ``""`` is
    ``<path>=``."""
    if isinstance(value, str):
        return f'{path}="{value}"' if value else f"{path}="
    return f"{path}={int(value)}"


def _non_finite_text(value: float) -> str:
    """A NaN or infinite ``value`` as every binding spells it: ``NaN``, ``Infinity`` or ``-Infinity``."""
    if math.isnan(value):
        return "NaN"
    return "Infinity" if value > 0 else "-Infinity"


def _refuse_none_keys(
    patch: Mapping[str, Any],
    clearable: Sequence[str] = (),
    path: str = "",
    public: Optional[Mapping[str, str]] = None,
) -> None:
    """Refuse ``None`` on a key of ``patch`` outside ``clearable``: ``<call> <path>.<key> must not be None``.

    ``public`` renames a key the message names (a parameter whose public name differs from its record key).
    """
    for key, value in patch.items():
        if value is None and key not in clearable:
            name = public.get(key, key) if public else key
            raise TypeError(_argument_message(f"{path}.{name}" if path else name, "must not be None"))


def _call_message(constraint: str, label: str = "") -> str:
    """``<Class>.<method> <constraint>`` for a refusal about the call itself rather than one of its arguments.

    ``label`` names the call when its frame is not on the stack yet (a wrapper refusing before the method runs).
    The call is omitted when none is on the stack, as under a protocol method such as ``len(workbook)``.
    """
    return " ".join(part for part in (label or _call_label(), constraint) if part)


def _checked_stated(given: Dict[str, object]) -> Dict[str, object]:
    """``given`` without its ``*_stated`` keys that are ``None`` (read-only keys, ignored); any other must be a ``bool``."""
    out = {key: value for key, value in given.items() if not (key.endswith("_stated") and value is None)}
    for key, value in out.items():
        if key.endswith("_stated"):
            _require_bool(value, key)
    return out


def _without_unstated(given: Dict[str, object], read: Callable[[], object]) -> Dict[str, object]:
    """``given`` without each field ``x`` passed back beside ``x_stated=False`` while the record ``read()``
    returns leaves ``x`` unstated at the same value.

    ``read`` is called once, and only when some ``*_stated`` key in ``given`` is ``False``.
    """
    unstated = [key for key, value in given.items() if key.endswith("_stated") and value is False]
    if not unstated:
        return given
    current = read()
    out = dict(given)
    for key in unstated:
        field = key[: -len("_stated")]
        value = getattr(current, field)
        # Same type too: True == 1 must not hide a bool passed for an int from the setter's own check.
        if field in out and getattr(current, key) is False and type(out[field]) is type(value) and out[field] == value:
            del out[field]
    return out


def _past_count(count: int, noun: str) -> str:
    """``is out of range (<count> <noun>)``, the noun plural unless ``count`` is 1: the wording every binding uses."""
    return f"is out of range ({count} {noun if count == 1 else noun + 's'})"


def _require_bool(value: Any, path: str) -> bool:
    """Return ``value`` when it is a ``bool``; an ``int``, ``None``, ``str`` or anything else is a ``TypeError``."""
    if not isinstance(value, bool):
        raise TypeError(_argument_message(path, "must be a boolean"))
    return value


def _require_bytes(value: Any, path: str) -> bytes:
    """``value`` as ``bytes`` when it supports the buffer protocol; else a ``TypeError``."""
    try:
        view = memoryview(value)  # type: ignore[arg-type]
    except TypeError:
        raise TypeError(_argument_message(path, "must be bytes-like")) from None
    return bytes(view)


def _require_optional_bool(value: Any, path: str) -> Optional[bool]:
    """Return ``value`` when it is ``None`` or a ``bool``; anything else is a ``TypeError``."""
    if value is not None and not isinstance(value, bool):
        raise TypeError(_argument_message(path, "must be a boolean or None"))
    return value


def _require_sequence(value: Any, path: str, constraint: str = "must be a sequence") -> None:
    """Refuse anything but a ``Sequence`` with ``constraint``; a ``str`` or ``bytes`` is not one here."""
    if isinstance(value, (str, bytes)) or not isinstance(value, Sequence):
        raise TypeError(_argument_message(path, constraint))


def _require_record(value: Any, kinds: Any, path: str, noun: str) -> None:
    """Refuse a ``value`` that is not an instance of ``kinds``: ``<call> <path> must be a(n) <noun>``.

    ``None`` is refused the same way, so a missing array element reads as the type it should have been. A
    dataclass ``value`` then has every required field checked (:func:`_require_fields`); a read record passed
    back is held to the ``*Input`` forms among ``kinds``, so a field one of them leaves optional may be ``None``.
    """
    if not isinstance(value, kinds):
        word = "an" if noun[:1] in "AEIOU" else "a"
        raise TypeError(_argument_message(path, f"must be {word} {noun}"))
    _require_fields(value, path, _input_optional(type(value), kinds if isinstance(kinds, tuple) else (kinds,)))


@functools.lru_cache(maxsize=None)
def _input_optional(cls: type, kinds: Tuple[type, ...]) -> FrozenSet[str]:
    """The fields a ``*Input`` dataclass of ``kinds`` declares and does not require, when ``cls`` is a read record."""
    out: set = set()
    if cls.__name__.endswith("Input"):
        return frozenset()
    for kind in kinds:
        if not (dataclasses.is_dataclass(kind) and kind.__name__.endswith("Input")):
            continue
        required = _required_field_names(kind)
        out |= {f.name for f in dataclasses.fields(kind) if f.init and f.name not in required}
    return frozenset(out)


@functools.lru_cache(maxsize=None)
def _required_field_names(cls: type) -> Tuple[str, ...]:
    """The fields of the dataclass ``cls`` that refuse ``None``: no default, no default factory, not ``Optional``."""
    try:
        hints = get_type_hints(cls)
    except Exception:  # noqa: BLE001 - an unresolved annotation falls back to its text
        hints = {}
    out = []
    for field in dataclasses.fields(cls):
        if not field.init or field.default is not dataclasses.MISSING:
            continue
        if field.default_factory is not dataclasses.MISSING:
            continue
        hint = hints.get(field.name, field.type)
        if isinstance(hint, str):
            nullable = "Optional[" in hint or "None" in hint
        else:
            nullable = hint is type(None) or type(None) in get_args(hint)
        if not nullable:
            out.append(field.name)
    return tuple(out)


def _require_fields(record: Any, path: str, optional: FrozenSet[str] = frozenset()) -> None:
    """Refuse ``None`` on a required field of the dataclass ``record``: ``<call> <path>.<field> is required``.

    A field named in ``optional`` is not required at this level. Nested dataclass values and sequences of them are
    walked too, an element at ``<path>.<field>[i]``.
    """
    if not dataclasses.is_dataclass(record) or isinstance(record, type):
        return
    required = set(_required_field_names(type(record))) - optional
    for field in dataclasses.fields(record):
        value = getattr(record, field.name, None)
        field_path = f"{path}.{field.name}"
        if value is None:
            if field.name in required:
                raise TypeError(_argument_message(field_path, "is required"))
        elif dataclasses.is_dataclass(value):
            _require_fields(value, field_path)
        elif isinstance(value, (list, tuple)):
            for i, element in enumerate(value):
                if dataclasses.is_dataclass(element):
                    _require_fields(element, f"{field_path}[{i}]")


def _require_number(value: Any, path: str, *, finite: bool = True) -> float:
    """Return ``value`` as a ``float`` when it is a real number.

    A ``bool``, ``None``, ``str`` or anything not a ``numbers.Real`` is a ``TypeError``; with
    ``finite`` a NaN or infinity is a ``ValueError``.
    """
    if isinstance(value, bool) or not isinstance(value, numbers.Real):
        raise TypeError(_argument_message(path, "must be a number"))
    try:
        number = float(value)
    except OverflowError:
        raise ValueError(_argument_message(path, "must be finite")) from None
    if finite and not math.isfinite(number):
        raise ValueError(_argument_message(path, "must be finite"))
    return number


def _coerce_integral(value: int, name: str) -> int:
    """Convert an integer, or an object with ``__index__``, to ``int``.

    A ``bool``, any ``float`` (``2.0`` included) and any non-integer raise
    ``TypeError``.
    """

    if isinstance(value, (bool, float)):
        raise TypeError(_argument_message(name, "must be an integer"))
    try:
        return operator.index(value)
    except TypeError:
        raise TypeError(_argument_message(name, "must be an integer")) from None


#: How an unsigned argument is classified when it is negative: a sheet position, any other
#: collection position, a grid coordinate or a quantity.
ARG_ROLE_NAMES = ("sheet", "position", "coordinate", "quantity")

# The first coordinate the grid cannot hold.
_COORDINATE_LIMIT = 1 << 31


def _uint(value: int, name: str, bits: int = 32, role: str = "quantity") -> int:
    """Validate ``value`` as an unsigned WASM argument of ``bits`` width.

    Every integer the C ABI takes by value crosses into WebAssembly as an
    ``i32``, and ``wasmtime`` marshals a Python ``int`` into that slot
    modulo 2**32 without complaint. An index the caller never intended --
    ``2**32 + 5``, or a negative produced by an arithmetic slip -- would
    therefore arrive on the engine side as a perfectly plausible
    coordinate (``5``) and silently overwrite an unrelated cell. The
    engine's own grid bounds cannot catch that: they see only the wrapped
    value.

    The same applies to an integer packed into a struct the ABI reads
    through a pointer, with a different failure: ``struct.pack`` rejects
    the value outright and raises ``struct.error``, which is not the
    exception this API documents and not one a caller catches. Both routes
    go through here so the diagnosis is the same either way.

    Args:
      value: the caller-supplied index, count, or length.
      name: the parameter name, used in the message.
      bits: width of the destination (32 for ``uint32_t`` / ``size_t``,
        16 and 8 for the narrower struct fields, which overflow well
        before an ``i32`` does).
      role: what the value addresses (:data:`ARG_ROLE_NAMES`). A negative
        ``"sheet"`` is a ``StatusCode.SHEET_INDEX_OUT_OF_RANGE`` failure, a negative
        ``"position"`` a ``StatusCode.INDEX_OUT_OF_RANGE`` one, and a negative
        ``"coordinate"`` or ``"quantity"`` (or a coordinate the grid cannot hold)
        a ``StatusCode.INVALID_ARGUMENT`` one.

    Returns:
      ``value`` as an ``int``, unchanged.

    Raises:
      TypeError: when ``value`` is not an integer (a ``float`` and a ``bool`` included).
      IndexOutOfRangeError: when ``value`` is a negative position or sheet position, or one
        that fits ``uint64_t`` but not ``bits``.
      InvalidArgumentError: when ``value`` is a negative coordinate or quantity, or a
        coordinate the grid cannot hold.
      ValueError: when ``value`` does not fit ``bits`` (a position or sheet position: ``uint64_t``).
    """
    ivalue = _coerce_integral(value, name)
    if ivalue < 0 or (role in ("sheet", "position") and (1 << bits) <= ivalue < (1 << 64)):
        if role == "sheet":
            raise FormulonError(
                StatusCode.SHEET_INDEX_OUT_OF_RANGE,
                _argument_message(f"{name} {ivalue}", "is out of range"),
                f"{name}={ivalue}",
            )
        if role == "position":
            raise FormulonError(
                StatusCode.INDEX_OUT_OF_RANGE,
                _argument_message(f"{name} {ivalue}", "is out of range"),
                f"{name}={ivalue}",
            )
        if role == "coordinate":
            raise FormulonError(
                StatusCode.INVALID_ARGUMENT,
                _argument_message(f"{name} {ivalue}", "is outside the grid"),
                f"{name}={ivalue}",
            )
        raise FormulonError(
            StatusCode.INVALID_ARGUMENT, _argument_message(name, "must not be negative"), f"{name}={ivalue}"
        )
    if role == "coordinate" and ivalue >= _COORDINATE_LIMIT:
        raise FormulonError(
            StatusCode.INVALID_ARGUMENT,
            _argument_message(f"{name} {ivalue}", "is outside the grid"),
            f"{name}={ivalue}",
        )
    if ivalue >= (1 << bits):
        raise ValueError(_argument_message(name, "is too large"))
    return ivalue


def _sint(value: int, name: str, bits: int = 32) -> int:
    """Validate ``value`` as a signed WASM argument of ``bits`` width.

    Signed counterpart of :func:`_uint`, for the ``int32_t`` parameters
    and struct fields (enum selectors, iteration caps, the ``-1``
    sentinels of the pivot date-group and show-as APIs) where a negative
    value is meaningful.

    Raises:
      TypeError: when ``value`` is not an integer (a ``float`` and a ``bool`` included).
      ValueError: when ``value`` does not fit a signed ``bits``-wide int.
    """
    ivalue = _coerce_integral(value, name)
    limit = 1 << (bits - 1)
    if ivalue < -limit or ivalue >= limit:
        raise ValueError(_argument_message(name, "is too large"))
    return ivalue


class ParseErrorCode(IntEnum):
    """Why a formula failed to parse; mirror of ``fm_parse_error_code_t`` in ``formulon_c.h``.

    Values are fixed and new codes are only appended. The ``ENTRY_*`` codes are
    refusals of formula entry that Excel applies on top of the grammar.
    """

    LEXER_INVALID_CHARACTER = 0
    LEXER_UNTERMINATED_STRING = 1
    LEXER_UNTERMINATED_SHEET_QUOTE = 2
    LEXER_INVALID_NUMBER_LITERAL = 3
    LEXER_INVALID_ERROR_LITERAL = 4
    LEXER_INVALID_ESCAPE = 5
    LEXER_INVALID_REFERENCE = 6
    LEXER_EXCESSIVE_LENGTH = 7
    UNEXPECTED_TOKEN = 8
    UNEXPECTED_EOF = 9
    EXPECTED_EXPRESSION = 10
    EXPECTED_CLOSE_PAREN = 11
    UNBALANCED_BRACES = 12
    ARRAY_ROW_MISMATCH = 13
    EXPECTED_RPAREN_OR_COMMA = 14
    EXPECTED_COMMA_OR_SEMI_IN_ARRAY = 15
    INVALID_REFERENCE = 16
    UNSUPPORTED_CONSTRUCT = 17
    EXPECTED_OPEN_PAREN = 18
    EXPECTED_COMMA = 19
    UNBALANCED_BRACKETS = 20
    INVALID_RANGE = 21
    NESTED_FORMULA_TOO_DEEP = 22
    TOO_MANY_ERRORS = 23
    LET_INVALID_NAME = 24
    LET_WRONG_ARITY = 25
    LAMBDA_INVALID_PARAM = 26
    LAMBDA_EMPTY = 27
    LAMBDA_DUPLICATE_PARAM = 28
    #: A built-in called with an argument count it refuses.
    ENTRY_WRONG_ARITY = 29
    #: A reference-only parameter given a non-reference.
    ENTRY_REFERENCE_REQUIRED = 30
    #: A built-in name typed with a sheet or book qualifier.
    ENTRY_QUALIFIED_BUILTIN = 31
    #: A tab, a carriage return, or a gap before a call's ``(``.
    ENTRY_REFUSED_WHITESPACE = 32
    #: ``_xlpm.`` typed before a cell-shaped name.
    ENTRY_PARAM_SHAPED_NAME = 33
    #: A second leading ``=``.
    ENTRY_DOUBLE_EQUALS = 34
    #: A leading byte-order mark.
    ENTRY_BOM_NOT_SUPPORTED = 35
    #: A malformed structured reference.
    STRUCTURED_REF_INVALID = 36
    #: ``ANCHORARRAY`` typed as a call instead of the ``#`` operator.
    ENTRY_ANCHOR_ARRAY_CALL = 37
    #: A macro-only function or command, or a dialog-form call such as ``ABS?(1)``.
    ENTRY_MACRO_CALL = 38
    #: A LAMBDA in a conditional-format or validation rule's formula, or in a conditional-format threshold's
    #: formula; a call to a defined name holding one is accepted.
    ENTRY_LAMBDA_IN_RULE = 39


@dataclass(frozen=True)
class ParseError:
    """Position of a formula syntax failure (``fm_parse_error_info_t``)."""

    #: The parse error code identifying the kind of failure.
    code: ParseErrorCode
    #: Offset of the first character of the offending span in the caller's text, in code points.
    start: int
    #: Offset one past the last character of the offending span, in code points.
    end: int
    #: The 1-based line of the failure.
    line: int
    #: The 1-based column of the failure within its line, in code points.
    column: int


# Statuses 1000..1014 are formula syntax failures; each records a ParseError.
_SYNTAX_STATUS_FIRST = 1000
_SYNTAX_STATUS_LAST = 1014

# The I/O statuses that mean the package cannot be opened as a workbook.
_INVALID_FILE_CODES = frozenset(
    {
        StatusCode.IO_ZIP_CORRUPT,
        StatusCode.IO_ZIP_BOMB,
        StatusCode.IO_ZIP_SLIP,
        StatusCode.IO_XML_PARSE,
        StatusCode.IO_RELATIONSHIP_BROKEN,
        StatusCode.IO_CONTENT_TYPE_INVALID,
        StatusCode.IO_SHEET_CORRUPT,
        StatusCode.IO_XLSB_RECORD_CORRUPT,
        StatusCode.IO_XLSB_RECORD_TRUNCATED,
        StatusCode.IO_XLSB_UNKNOWN_RECORD,
        StatusCode.IO_XLSB_UNSUPPORTED_PTG,
        StatusCode.IO_XLSB_CORRUPT,
    }
)


class FormulonError(Exception):
    """Raised for failures of the Formulon engine and of argument validation.

    ``FormulonError(code, message="", context="", parse_error=None)`` builds a
    host-side error. Constructing it with a status that has a dedicated
    subclass yields that subclass (:class:`IndexOutOfRangeError`,
    :class:`InvalidArgumentError`, :class:`AlreadyExistsError`,
    :class:`FormulaSyntaxError`, :class:`InvalidFileError`, :class:`NotFoundError`,
    :class:`WorkbookClosedError`, :class:`OutOfMemoryError`), so ``except
    IndexError`` / ``except ValueError`` / ``except KeyError`` / ``except
    MemoryError`` also catch the matching failures. A
    status without one yields the class of its module range
    (:class:`EvaluationError`, :class:`FunctionError`, :class:`RecalcError`,
    :class:`IoError`, :class:`SecurityError`, :class:`BindingError`,
    :class:`PivotError`, :class:`PrintError`).

    ``str(e)`` is ``[CODE_NAME] message`` (``[INVALID_ARGUMENT] unknown
    function``); the context is only in :attr:`context`.

    The message and context are copied out when the failure is detected, so
    they stay valid whatever later calls do.

    Defined here rather than in :mod:`formulon._workbook` (which
    re-exports it) so the low-level export trampoline below can raise it
    directly on a trap, without importing back into the module that
    imports ``LIB`` from here.
    """

    #: The ``StatusCode`` member of the failure; a plain ``int`` for a value the enum does not list.
    code: Union[StatusCode, int]
    #: The human-readable description of the failure.
    message: str
    #: Structured detail as space-separated ``key=value`` pairs (``key=5 sheet_count=1``); empty when there is
    #: none. A calculation failure after an edit takes effect includes ``edit=applied``.
    context: str
    #: Where the formula failed to parse; ``None`` for a failure that is not a formula syntax error.
    parse_error: Optional[ParseError]

    def __new__(cls, code: int, *args: object, **kwargs: object) -> "FormulonError":
        if cls is FormulonError:
            if _SYNTAX_STATUS_FIRST <= code <= _SYNTAX_STATUS_LAST:
                cls = FormulaSyntaxError
            elif code in INDEX_OUT_OF_RANGE_CODES:
                cls = IndexOutOfRangeError
            elif code == StatusCode.INVALID_ARGUMENT:
                cls = InvalidArgumentError
            elif code == StatusCode.ALREADY_EXISTS:
                cls = AlreadyExistsError
            elif code in NOT_FOUND_CODES:
                cls = NotFoundError
            elif code == StatusCode.BINDING_INVALID_HANDLE:
                cls = WorkbookClosedError
            elif code == StatusCode.OUT_OF_MEMORY:
                cls = OutOfMemoryError
            elif code in _INVALID_FILE_CODES:
                cls = InvalidFileError
            else:
                cls = globals().get(range_class_name(int(code)), FormulonError)
        # Not super(): MemoryError.__new__ refuses a class whose first base is not MemoryError.
        return Exception.__new__(cls)

    def __init__(
        self,
        code: int,
        message: str = "",
        context: str = "",
        parse_error: Optional[ParseError] = None,
    ) -> None:
        self.code = _enum(StatusCode, int(code))
        self.message = message
        self.context = context
        self.parse_error = parse_error
        super().__init__(message)

    @classmethod
    def _from_engine(cls, status: int) -> "FormulonError":
        """The error for a non-zero ``status`` the engine just returned, with its recorded diagnostic."""
        message, context = LIB.last_diagnostic(int(status))
        return cls(status, message, context, LIB.last_parse_error(int(status)))

    def __str__(self) -> str:
        # Also keeps `KeyError` (a base of `NotFoundError`) from rendering the
        # message through `repr`.
        name = self.code.name if isinstance(self.code, StatusCode) else str(self.code)
        return f"[{name}] {self.message}" if self.message else f"[{name}]"


class InvalidArgumentError(FormulonError, ValueError):
    """The engine refused an argument (``StatusCode.INVALID_ARGUMENT``)."""


class AlreadyExistsError(FormulonError, ValueError):
    """A name or id is already taken (``StatusCode.ALREADY_EXISTS``)."""


class FormulaSyntaxError(FormulonError, ValueError):
    """A formula or reference text failed to parse (statuses 1000 to 1014).

    Not an :class:`InvalidArgumentError`: a parse failure is its own range.

    ``parse_error`` locates the offending span (see :class:`ParseError`) and is
    ``None`` when the engine recorded no position.
    """


class NotFoundError(FormulonError, KeyError):
    """A named item does not exist (``NOT_FOUND`` and its variants)."""


class IndexOutOfRangeError(FormulonError, IndexError):
    """An index is past the end of its collection.

    A sheet position past the end is ``StatusCode.SHEET_INDEX_OUT_OF_RANGE``; every
    other position is ``StatusCode.INDEX_OUT_OF_RANGE``.
    """


class WorkbookClosedError(FormulonError, ValueError):
    """The workbook was used after :meth:`~formulon.Workbook.close` (``BINDING_INVALID_HANDLE``)."""


class OutOfMemoryError(FormulonError, MemoryError):
    """The engine had no memory for the work (``StatusCode.OUT_OF_MEMORY``).

    :attr:`context` has ``part=heap`` when the WebAssembly heap could not hold the work and ``part=xml`` when a
    piece of XML could not be built; it can also be empty. The process and its workbooks stay usable. A refused
    load returns no workbook, a refused save returns nothing and leaves the workbook as it was, and a refused
    calculation leaves the dirty cells dirty. An edit whose context has ``edit=applied`` took effect before the
    failure. After ``part=xml`` on an edit of several parts, some can still describe the workbook before it:
    discard the workbook without saving it and load the original again.
    """


class EvaluationError(FormulonError):
    """A failure in the evaluator (statuses 2000 to 2999)."""


class FunctionError(FormulonError):
    """A failure in a worksheet function (statuses 3000 to 3999)."""


class RecalcError(FormulonError):
    """A failure in the dependency graph or recalculation (statuses 4000 to 4999)."""


class IoError(FormulonError):
    """A failure reading or writing a file or part (statuses 5000 to 5999).

    Raised for every I/O status without a narrower class, such as an
    unsupported image (``StatusCode.IO_IMAGE_UNSUPPORTED``).
    """


class SecurityError(FormulonError):
    """A failure in encryption or the security envelope (statuses 6000 to 6999)."""


class BindingError(FormulonError):
    """A failure at the binding or C API boundary (statuses 7000 to 7999)."""


class PivotError(FormulonError):
    """A failure in pivot evaluation or authoring (statuses 8000 to 8999)."""


class PrintError(FormulonError):
    """A failure in print layout (statuses 9000 to 9999)."""


class InvalidFileError(IoError, ValueError):
    """The bytes cannot be opened as a workbook package.

    Raised for a corrupt or hostile archive, unparsable XML, broken
    relationships or content types, and corrupt XLSB records. A damaged part
    the workbook still opens without (a drawing, a chart) is not one.
    """


class _NoCopy:
    """Mixin refusing ``copy.copy``, ``copy.deepcopy`` and stdlib serialization.

    A handle owns or borrows engine state that a copy would share and later
    destroy; a workbook moves between processes as ``Workbook.load(wb.save())``.
    """

    __slots__ = ()

    def _refuse_copy(self) -> "TypeError":
        return TypeError(f"{type(self).__name__} cannot be copied; use Workbook.load(wb.save())")

    def __copy__(self):
        raise self._refuse_copy()

    def __deepcopy__(self, memo):
        raise self._refuse_copy()

    def __reduce_ex__(self, protocol):
        raise self._refuse_copy()


# Generated from the current working-tree C header and WASM export manifest:
# {src/c_api/formulon_c.h declarations returning fm_status_t} intersection
# {tools/wasm/capi_exports.txt}. Keep this literal so the drift checker can
# validate the binding without importing this module (or wasmtime).
_STATUS_RETURNING_EXPORT_NAMES = (
    "fm_get_last_parse_error",
    "fm_host_call_get_arg_count",
    "fm_host_call_get_arg_dimensions",
    "fm_host_call_get_arg_kind",
    "fm_host_call_get_arg_value_at",
    "fm_host_call_get_arg_value_count",
    "fm_host_call_get_arg_area_at",
    "fm_host_call_get_arg_area_count",
    "fm_host_call_get_arg_area_value_at",
    "fm_host_call_get_arg_area_value_count",
    "fm_host_call_get_caller",
    "fm_host_call_set_error_message",
    "fm_host_call_set_result_array",
    "fm_host_call_set_result_value",
    "fm_host_call_create_token",
    "fm_workbook_post_host_result_value",
    "fm_workbook_post_host_result_array",
    "fm_workbook_post_host_failure",
    "fm_workbook_set_host_result_listener",
    "fm_workbook_has_pending_host_calls",
    "fm_sheet_get_tab_color",
    "fm_sheet_set_tab_color",
    "fm_sheet_reset_cell_xf_index",
    "fm_sheet_get_cell_xf_index",
    "fm_cell_nodes_get_node_at",
    "fm_cell_range_get_cell_at",
    "fm_cell_range_get_cell_count",
    "fm_cell_range_next_cursor",
    "fm_sheet_set_cell_xf_index",
    "fm_cf_results_get_cell_at",
    "fm_cf_results_get_match_at",
    "fm_chart_get_axis_at",
    "fm_chart_data_get_axis_title_at",
    "fm_chart_data_get_category_at",
    "fm_chart_data_get_category_level_at",
    "fm_chart_data_get_category_level_count",
    "fm_chart_data_get_info",
    "fm_chart_data_get_range_at",
    "fm_chart_data_get_series_at",
    "fm_chart_data_get_series_points",
    "fm_chart_data_get_unresolved_at",
    "fm_chart_get_hidden_category_at",
    "fm_chart_get_info",
    "fm_chart_get_legend_hidden_at",
    "fm_chart_get_plot_at",
    "fm_chart_get_plot_axis_id_at",
    "fm_chart_get_series_at",
    "fm_chart_get_series_literal_at",
    "fm_chart_get_series_point_at",
    "fm_get_collation_classes",
    "fm_canonicalize_formula",
    "fm_localize_formula",
    "fm_canonicalize_function_name",
    "fm_localize_function_name",
    "fm_localize_defined_name",
    "fm_canonicalize_defined_name",
    "fm_get_function_metadata",
    "fm_get_function_name_at",
    "fm_get_locale_error_name_at",
    "fm_get_locale_facts",
    "fm_pagination_get_row_break_at",
    "fm_pagination_get_margins",
    "fm_pagination_get_page_at",
    "fm_pagination_get_page_order",
    "fm_pagination_get_paper",
    "fm_pagination_get_print_area_at",
    "fm_pagination_get_print_titles",
    "fm_pagination_get_printable",
    "fm_pagination_get_scale",
    "fm_pagination_get_column_break_at",
    "fm_pivot_report_get_cell_at",
    "fm_pivot_report_get_bounds",
    "fm_set_log_min_level",
    "fm_set_log_sink",
    "fm_sheet_add_chart_series",
    "fm_sheet_add_data_table",
    "fm_sheet_set_hyperlink",
    "fm_sheet_insert_hyperlink_at",
    "fm_sheet_add_merge",
    "fm_sheet_add_protected_range",
    "fm_sheet_set_row_break",
    "fm_sheet_add_slicer",
    "fm_sheet_add_sparkline_group",
    "fm_sheet_add_threaded_comment",
    "fm_sheet_add_validation",
    "fm_sheet_apply_auto_filter",
    "fm_sheet_get_cell_rect_pt",
    "fm_sheet_get_cells_in_range",
    "fm_sheet_add_cf_rule",
    "fm_sheet_clear_cf_rules",
    "fm_sheet_get_cf_rule_count",
    "fm_sheet_get_cf_rule",
    "fm_sheet_get_cf_rule_at",
    "fm_sheet_remove_cf_rule",
    "fm_sheet_remove_cf_rule_at",
    "fm_sheet_set_cf_rule_priority_at",
    "fm_sheet_get_chart_data",
    "fm_sheet_get_chart",
    "fm_sheet_get_chart_preview",
    "fm_sheet_clear_auto_filter_criteria",
    "fm_sheet_clear_breaks",
    "fm_sheet_reset_column_xf_index",
    "fm_sheet_reset_column_width",
    "fm_sheet_clear_hyperlinks",
    "fm_sheet_clear_merges",
    "fm_sheet_reset_row_height",
    "fm_sheet_reset_row_xf_index",
    "fm_sheet_clear_validations",
    "fm_sheet_get_column_break_at",
    "fm_sheet_convert_column_chars_to_pt",
    "fm_sheet_convert_column_pt_to_chars",
    "fm_sheet_get_column_width_pt",
    "fm_sheet_get_data_table",
    "fm_sheet_get_drawing_object_at",
    "fm_sheet_get_drawing_object",
    "fm_sheet_get_drawing_object_count",
    "fm_sheet_update_threaded_comment",
    "fm_sheet_evaluate_auto_filter",
    "fm_sheet_get_auto_filter",
    "fm_sheet_get_auto_filter_xml",
    "fm_sheet_get_circular_reference_at",
    "fm_sheet_get_circular_reference_count",
    "fm_sheet_is_cell_stale",
    "fm_sheet_get_column_layout_at",
    "fm_sheet_get_column_layout_count",
    "fm_sheet_get_comment",
    "fm_sheet_get_comment_at",
    "fm_sheet_get_comment_count",
    "fm_sheet_get_comment_visible",
    "fm_sheet_get_effective_style",
    "fm_sheet_get_format_defaults",
    "fm_sheet_get_header_footer_xml",
    "fm_sheet_get_hyperlink_at",
    "fm_sheet_get_hyperlink",
    "fm_sheet_get_hyperlink_count",
    "fm_sheet_get_picture",
    "fm_sheet_get_picture_info",
    "fm_sheet_get_cell_picture",
    "fm_workbook_get_cell_picture",
    "fm_sheet_set_cell_picture",
    "fm_sheet_get_merge_at",
    "fm_sheet_get_merge_count",
    "fm_sheet_get_page_margins",
    "fm_sheet_get_page_margins_xml",
    "fm_sheet_get_page_setup",
    "fm_sheet_get_print_options",
    "fm_sheet_get_header_footer",
    "fm_sheet_get_page_setup_xml",
    "fm_sheet_get_print_area",
    "fm_sheet_get_print_options_xml",
    "fm_sheet_get_print_titles",
    "fm_sheet_get_protected_range",
    "fm_sheet_get_protected_range_at",
    "fm_sheet_get_sheet_protection",
    "fm_sheet_get_row_layout_at",
    "fm_sheet_get_row_layout_count",
    "fm_sheet_get_selection",
    "fm_sheet_get_sheet_pr_xml",
    "fm_sheet_get_validation_at",
    "fm_sheet_get_validation_count",
    "fm_sheet_get_view",
    "fm_sheet_update_view",
    "fm_sheet_add_chart",
    "fm_sheet_add_shape",
    "fm_sheet_get_invalid_cells",
    "fm_sheet_get_merges_in_range",
    "fm_sheet_get_protected_range_count",
    "fm_sheet_get_range_xf_bases",
    "fm_sheet_get_range_xf_bases_excluding",
    "fm_sheet_get_cell_xf_indices",
    "fm_sheet_remap_range_xfs",
    "fm_sheet_remove_chart_series",
    "fm_sheet_remove_data_table",
    "fm_sheet_remove_drawing",
    "fm_sheet_remove_hyperlink",
    "fm_sheet_remove_hyperlink_at",
    "fm_sheet_remove_merge",
    "fm_sheet_remove_merge_at",
    "fm_sheet_remove_protected_range",
    "fm_sheet_remove_protected_range_at",
    "fm_sheet_remove_sparkline_group",
    "fm_sheet_remove_threaded_comment",
    "fm_sheet_remove_validation",
    "fm_sheet_restore_drawing",
    "fm_sheet_restore_range_xfs",
    "fm_sheet_get_row_break_at",
    "fm_sheet_get_row_height_pt",
    "fm_sheet_set_auto_filter",
    "fm_sheet_set_auto_filter_xml",
    "fm_sheet_update_chart_axis",
    "fm_sheet_update_chart_display",
    "fm_sheet_set_chart_filter",
    "fm_sheet_update_chart_legend",
    "fm_sheet_update_chart_plot",
    "fm_sheet_update_chart_point",
    "fm_sheet_update_chart_series",
    "fm_sheet_set_chart_source",
    "fm_sheet_set_chart_title",
    "fm_sheet_set_chart_type",
    "fm_sheet_set_column_collapsed",
    "fm_sheet_set_column_hidden",
    "fm_sheet_set_column_outline",
    "fm_sheet_set_column_xf_index",
    "fm_sheet_set_column_width",
    "fm_sheet_set_comment",
    "fm_sheet_set_comment_visible",
    "fm_sheet_set_drawing_z_order",
    "fm_sheet_update_format_defaults",
    "fm_sheet_update_header_footer",
    "fm_sheet_set_header_footer_xml",
    "fm_sheet_update_page_margins",
    "fm_sheet_set_page_margins_xml",
    "fm_sheet_update_page_setup",
    "fm_sheet_set_page_setup_xml",
    "fm_sheet_set_print_area",
    "fm_sheet_update_print_options",
    "fm_sheet_set_print_options_xml",
    "fm_sheet_set_print_titles",
    "fm_sheet_set_sheet_protection",
    "fm_sheet_set_range_xf_index",
    "fm_sheet_set_row_auto_height",
    "fm_sheet_set_row_collapsed",
    "fm_sheet_set_row_height",
    "fm_sheet_set_row_hidden",
    "fm_sheet_set_row_outline",
    "fm_sheet_set_row_xf_index",
    "fm_sheet_set_selection",
    "fm_sheet_set_sheet_pr_xml",
    "fm_sheet_get_shape",
    "fm_sheet_get_shape_effective_style",
    "fm_sheet_get_slicer",
    "fm_sheet_snapshot_drawing",
    "fm_sheet_snapshot_range_xfs",
    "fm_sheet_get_sparkline_at",
    "fm_sheet_get_sparkline_group_at",
    "fm_sheet_get_sparkline_group_count",
    "fm_sheet_get_threaded_comment_at",
    "fm_sheet_get_threaded_comment",
    "fm_sheet_get_threaded_comment_count",
    "fm_sheet_update_protected_range",
    "fm_sheet_update_protected_range_at",
    "fm_sheet_update_picture",
    "fm_sheet_update_shape",
    "fm_sheet_update_slicer",
    "fm_sheet_update_sparkline_group",
    "fm_sheet_validate_value",
    "fm_sheet_get_width_model",
    "fm_workbook_add_batch",
    "fm_workbook_add_border",
    "fm_workbook_add_cell_style_xf",
    "fm_workbook_add_cell_xf",
    "fm_workbook_add_dxf",
    "fm_workbook_add_fill",
    "fm_workbook_add_font",
    "fm_workbook_add_number_format",
    "fm_workbook_get_border_at",
    "fm_workbook_get_border_count",
    "fm_workbook_get_cell_style_at",
    "fm_workbook_get_cell_style",
    "fm_workbook_get_cell_style_count",
    "fm_workbook_get_cell_style_xf_at",
    "fm_workbook_get_cell_style_xf_count",
    "fm_workbook_get_cell_xf_at",
    "fm_workbook_get_cell_xf_count",
    "fm_workbook_get_dxf_at",
    "fm_workbook_get_dxf_count",
    "fm_workbook_get_fill_at",
    "fm_workbook_get_fill_count",
    "fm_workbook_get_font_at",
    "fm_workbook_get_font_count",
    "fm_workbook_get_number_format",
    "fm_workbook_get_number_format_at",
    "fm_workbook_get_number_format_count",
    "fm_workbook_get_table_style_at",
    "fm_workbook_get_table_style",
    "fm_workbook_get_table_style_count",
    "fm_workbook_get_table_style_defaults",
    "fm_workbook_remove_cell_style",
    "fm_workbook_set_cell_style_xf",
    "fm_workbook_remove_table_style",
    "fm_workbook_set_cell_style",
    "fm_workbook_set_font",
    "fm_workbook_set_table_style",
    "fm_workbook_update_table_style_defaults",
    "fm_compare_text",
    "fm_workbook_add_person",
    "fm_workbook_add_sheet",
    "fm_workbook_get_calc_mode",
    "fm_workbook_get_compatibility_version",
    "fm_workbook_get_calc_on_save",
    "fm_sheet_get_cell_at",
    "fm_sheet_get_cell_count",
    "fm_sheet_evaluate_cf_range",
    "fm_workbook_copy_sheet",
    "fm_workbook_create_default",
    "fm_workbook_create_empty",
    "fm_workbook_create_for_profile",
    "fm_workbook_get_date1904",
    "fm_workbook_get_defined_name_at",
    "fm_workbook_get_defined_name",
    "fm_workbook_remove_defined_name",
    "fm_sheet_delete_cells",
    "fm_sheet_delete_columns",
    "fm_sheet_delete_rows",
    "fm_sheet_get_dependents",
    "fm_sheet_evaluate_cf_formula",
    "fm_sheet_evaluate_formula_array",
    "fm_value_array_get_dimensions",
    "fm_value_array_get_value_count",
    "fm_value_array_get_value_at",
    "fm_workbook_get_profile_id",
    "fm_workbook_get_external_link_at",
    "fm_workbook_get_external_link_count",
    "fm_workbook_get_location",
    "fm_workbook_format_reference",
    "fm_workbook_format_value",
    "fm_workbook_get_full_precision",
    "fm_workbook_get_active_sheet",
    "fm_sheet_get_array_formula",
    "fm_sheet_get_cell_phonetic",
    "fm_sheet_get_cell_phonetic_properties",
    "fm_sheet_get_cell_phonetic_run_at",
    "fm_sheet_get_cell_phonetic_run_count",
    "fm_sheet_get_cell_show_phonetic",
    "fm_sheet_get_show_phonetic_cells",
    "fm_sheet_get_display_text",
    "fm_sheet_get_formula",
    "fm_sheet_get_formula_r1c1",
    "fm_workbook_get_iterative",
    "fm_workbook_get_workbook_protection",
    "fm_workbook_get_theme_colors",
    "fm_workbook_get_theme_fonts",
    "fm_sheet_get_value",
    "fm_sheet_insert_cells",
    "fm_sheet_insert_columns",
    "fm_sheet_insert_rows",
    "fm_sheet_get_lambda_text",
    "fm_workbook_load",
    "fm_workbook_get_memory_usage",
    "fm_workbook_move_sheet",
    "fm_sheet_paginate",
    "fm_workbook_parse_reference",
    "fm_sheet_recalc_viewport",
    "fm_workbook_get_passthrough_at",
    "fm_workbook_has_passthrough",
    "fm_workbook_get_person_at",
    "fm_workbook_get_person",
    "fm_workbook_get_person_count",
    "fm_workbook_get_pinned_now",
    "fm_workbook_add_pivot_cache_calculated_field",
    "fm_workbook_remove_pivot_cache_calculated_field",
    "fm_workbook_set_pivot_cache_calculated_field_formula",
    "fm_workbook_add_pivot_cache_calculated_item",
    "fm_workbook_get_pivot_cache_calculated_item_at",
    "fm_workbook_get_pivot_cache_calculated_item_count",
    "fm_workbook_move_pivot_cache_calculated_item",
    "fm_workbook_remove_pivot_cache_calculated_item",
    "fm_workbook_set_pivot_cache_calculated_item_formula",
    "fm_workbook_get_pivot_cache_count",
    "fm_workbook_add_pivot_cache",
    "fm_workbook_add_pivot_cache_field",
    "fm_workbook_add_pivot_cache_field_shared_item_blank",
    "fm_workbook_add_pivot_cache_field_shared_item_bool",
    "fm_workbook_add_pivot_cache_field_shared_item_date",
    "fm_workbook_add_pivot_cache_field_shared_item_error",
    "fm_workbook_add_pivot_cache_field_shared_item_number",
    "fm_workbook_add_pivot_cache_field_shared_item_text",
    "fm_workbook_clear_pivot_cache_fields",
    "fm_workbook_clear_pivot_cache_field_shared_items",
    "fm_workbook_get_pivot_cache_field_count",
    "fm_workbook_get_pivot_cache_field_formula",
    "fm_workbook_get_pivot_cache_field_name",
    "fm_workbook_get_pivot_cache_field_index",
    "fm_workbook_get_pivot_cache_field_types",
    "fm_workbook_get_pivot_cache_field_shared_item_count",
    "fm_workbook_is_pivot_cache_field_shared_item_date",
    "fm_workbook_is_pivot_cache_record_value_date",
    "fm_workbook_get_pivot_cache_field_shared_item_value",
    "fm_workbook_get_pivot_cache_options",
    "fm_workbook_refresh_pivot_cache",
    "fm_workbook_get_pivot_cache_worksheet_source",
    "fm_workbook_get_pivot_cache_worksheet_source_range",
    "fm_workbook_get_pivot_cache_id_at",
    "fm_workbook_add_pivot_cache_record",
    "fm_workbook_clear_pivot_cache_records",
    "fm_workbook_get_pivot_cache_record_count",
    "fm_workbook_set_pivot_cache_record_blank",
    "fm_workbook_set_pivot_cache_record_bool",
    "fm_workbook_set_pivot_cache_record_date",
    "fm_workbook_set_pivot_cache_record_error",
    "fm_workbook_set_pivot_cache_record_number",
    "fm_workbook_set_pivot_cache_record_text",
    "fm_workbook_remove_pivot_cache",
    "fm_workbook_update_pivot_cache_options",
    "fm_workbook_set_pivot_cache_worksheet_source",
    "fm_sheet_get_pivot_page_field_order",
    "fm_sheet_set_pivot_page_field_order",
    "fm_sheet_get_pivot_count",
    "fm_sheet_add_pivot",
    "fm_sheet_add_pivot_data_field",
    "fm_sheet_get_pivot_data_field_at",
    "fm_sheet_clear_pivot_data_fields",
    "fm_sheet_get_pivot_data_field_count",
    "fm_sheet_get_pivot_data_field_default_name",
    "fm_sheet_set_pivot_data_field",
    "fm_sheet_add_pivot_field_item",
    "fm_sheet_add_pivot_field_item_by_cache_index",
    "fm_sheet_get_pivot_field_at",
    "fm_sheet_clear_pivot_fields",
    "fm_sheet_clear_pivot_field_items",
    "fm_sheet_get_pivot_field_count",
    "fm_sheet_get_pivot_field_item_at",
    "fm_sheet_get_pivot_field_item_count",
    "fm_sheet_set_pivot_field_axis",
    "fm_sheet_set_pivot_field_date_group",
    "fm_sheet_get_pivot_field_date_group",
    "fm_sheet_set_pivot_field_numeric_group",
    "fm_sheet_get_pivot_field_numeric_group",
    "fm_sheet_update_pivot_field",
    "fm_sheet_update_pivot_field_item",
    "fm_sheet_add_pivot_filter",
    "fm_sheet_get_pivot_filter_at",
    "fm_sheet_clear_pivot_filters",
    "fm_sheet_get_pivot_filter_count",
    "fm_sheet_remove_pivot_filter",
    "fm_sheet_get_pivot_cache_id",
    "fm_sheet_get_pivot_column_field_order",
    "fm_sheet_get_pivot_grand_totals",
    "fm_sheet_get_pivot_report_layout",
    "fm_sheet_get_pivot_name",
    "fm_sheet_get_pivot_index",
    "fm_sheet_get_pivot_runtime_id",
    "fm_sheet_resolve_pivot_runtime_id",
    "fm_sheet_get_pivot_options",
    "fm_sheet_get_pivot_row_field_order",
    "fm_sheet_get_pivot_style_options",
    "fm_sheet_get_pivot_layout",
    "fm_sheet_project_pivot",
    "fm_sheet_is_pivot_projection_pending",
    "fm_sheet_get_pivot_spill",
    "fm_sheet_remove_pivot",
    "fm_sheet_set_pivot_anchor",
    "fm_sheet_set_pivot_column_field_order",
    "fm_sheet_update_pivot_grand_totals",
    "fm_sheet_set_pivot_report_layout",
    "fm_sheet_rename_pivot",
    "fm_sheet_update_pivot_options",
    "fm_sheet_set_pivot_row_field_order",
    "fm_sheet_update_pivot_style_options",
    "fm_sheet_show_pivot_details",
    "fm_sheet_get_precedents",
    "fm_get_image_info",
    "fm_workbook_get_diagnostics",
    "fm_workbook_has_dirty_cells",
    "fm_workbook_recalc",
    "fm_workbook_recalc_full",
    "fm_workbook_recalc_data_tables",
    "fm_workbook_get_ref_mode",
    "fm_workbook_remove_person",
    "fm_workbook_remove_sheet",
    "fm_workbook_rename_sheet",
    "fm_workbook_reset_theme",
    "fm_workbook_apply_theme",
    "fm_workbook_save_theme",
    "fm_workbook_resolve_color",
    "fm_workbook_resolve_defined_name_key",
    "fm_workbook_save",
    "fm_workbook_save_with_diagnostics",
    "fm_workbook_set_active_sheet",
    "fm_sheet_set_array_formula",
    "fm_sheet_set_blank",
    "fm_sheet_set_bool",
    "fm_sheet_set_cell_block",
    "fm_workbook_set_calc_mode",
    "fm_workbook_begin_edit_batch",
    "fm_workbook_end_edit_batch",
    "fm_workbook_set_compatibility_version",
    "fm_workbook_set_calc_on_save",
    "fm_sheet_set_cell_phonetic",
    "fm_sheet_set_cell_phonetic_properties",
    "fm_sheet_set_cell_phonetic_runs",
    "fm_sheet_set_cell_show_phonetic",
    "fm_workbook_set_date1904",
    "fm_workbook_set_default_font",
    "fm_workbook_set_defined_name",
    "fm_sheet_set_error",
    "fm_workbook_set_profile_id",
    "fm_workbook_set_location",
    "fm_sheet_set_formula",
    "fm_workbook_set_full_precision",
    "fm_workbook_update_iterative",
    "fm_workbook_set_iterative_progress",
    "fm_sheet_set_number",
    "fm_workbook_set_pinned_now",
    "fm_convert_civil_to_serial",
    "fm_convert_serial_to_civil",
    "fm_workbook_set_workbook_protection",
    "fm_workbook_set_ref_mode",
    "fm_sheet_set_text",
    "fm_workbook_set_theme_colors",
    "fm_workbook_set_theme_fonts",
    "fm_workbook_set_theme_script_font",
    "fm_workbook_get_sheet_name",
    "fm_workbook_get_sheet_index",
    "fm_sheet_get_spill",
    "fm_workbook_resolve_table_runtime_id",
    "fm_workbook_get_theme_script_font_at",
    "fm_workbook_get_theme_script_font",
    "fm_workbook_get_theme_script_font_count",
    "fm_cell_nodes_get_node_count",
    "fm_cf_results_get_cell_count",
    "fm_get_function_count",
    "fm_get_locale_error_name_count",
    "fm_pagination_get_column_break_count",
    "fm_pagination_get_page_count",
    "fm_pagination_get_print_area_count",
    "fm_pagination_get_row_break_count",
    "fm_pivot_report_get_cell_count",
    "fm_sheet_get_column_break_count",
    "fm_sheet_get_row_break_count",
    "fm_workbook_get_defined_name_count",
    "fm_workbook_get_passthrough_count",
    "fm_workbook_get_sheet_count",
    "fm_sheet_add_picture",
    "fm_sheet_add_table",
    "fm_sheet_apply_table_auto_filter",
    "fm_sheet_clear_table_auto_filter_criteria",
    "fm_sheet_evaluate_table_auto_filter",
    "fm_sheet_get_table_at",
    "fm_sheet_get_table_auto_filter",
    "fm_sheet_get_table_column_at",
    "fm_sheet_get_table_column_index",
    "fm_sheet_get_table_count",
    "fm_sheet_get_table_runtime_id",
    "fm_sheet_get_table_style_options",
    "fm_sheet_insert_table_columns",
    "fm_sheet_insert_table_rows",
    "fm_sheet_remove_table",
    "fm_sheet_rename_table",
    "fm_sheet_rename_table_column",
    "fm_sheet_set_chart_legend",
    "fm_sheet_set_column_break",
    "fm_sheet_set_table_auto_filter",
    "fm_sheet_update_sheet_protection",
    "fm_sheet_update_table",
    "fm_sheet_update_table_style_options",
    "fm_workbook_get_table_index",
    "fm_get_profile_id_at",
    "fm_get_profile_id_count",
    "fm_sheet_get_sparkline_group",
    "fm_sheet_get_validation",
    "fm_sheet_get_visibility",
    "fm_sheet_get_kind",
    "fm_sheet_get_chartsheet_chart",
    "fm_sheet_get_chartsheet_protection",
    "fm_sheet_set_chartsheet_protection",
    "fm_sheet_set_pivot_field_subtotal_functions",
    "fm_sheet_set_value",
    "fm_sheet_set_visibility",
    "fm_sheet_update_cell_format",
    "fm_sheet_update_cf_rule",
    "fm_sheet_update_cf_rule_at",
    "fm_sheet_update_drawing",
    "fm_sheet_update_validation",
    "fm_workbook_get_pivot_cache_record_value",
    "fm_workbook_add_host_function",
    "fm_workbook_clear_host_functions",
    "fm_workbook_get_host_function",
    "fm_workbook_get_host_function_at",
    "fm_workbook_get_host_function_count",
    "fm_workbook_remove_host_function",
    "fm_workbook_set_border",
    "fm_workbook_set_cell_xf",
    "fm_workbook_set_dxf",
    "fm_workbook_set_fill",
)
_STATUS_RETURNING_EXPORTS = frozenset(_STATUS_RETURNING_EXPORT_NAMES)

_HOST_CALLBACK_ALLOWED_EXPORTS = frozenset(
    {
        "fm_host_call_get_arg_count",
        "fm_host_call_get_arg_dimensions",
        "fm_host_call_get_arg_kind",
        "fm_host_call_get_arg_value_at",
        "fm_host_call_get_arg_value_count",
        "fm_host_call_get_arg_area_at",
        "fm_host_call_get_arg_area_count",
        "fm_host_call_get_arg_area_value_at",
        "fm_host_call_get_arg_area_value_count",
        "fm_host_call_get_caller",
        "fm_host_call_set_error_message",
        "fm_host_call_set_result_array",
        "fm_host_call_set_result_value",
        "fm_host_call_create_token",
        "fm_workbook_post_host_result_value",
        "fm_workbook_post_host_result_array",
        "fm_workbook_post_host_failure",
        "fm_workbook_has_pending_host_calls",
        "malloc",
        "free",
        "fm_get_last_error_message",
        "fm_get_last_error_context",
        "fm_get_last_parse_error",
        # Result conversion for Python datetime/date values is stateless and
        # does not expose a workbook or worksheet handle.
        "fm_convert_civil_to_serial",
    }
)


# ---------------------------------------------------------------------------
# ValueKind enum (matches fm_value_kind_t)
# ---------------------------------------------------------------------------


class ValueKind(IntEnum):
    """Mirror of ``fm_value_kind_t`` in ``formulon_c.h``."""

    BLANK = 0
    NUMBER = 1
    BOOL = 2
    TEXT = 3
    ERROR = 4
    ARRAY = 5
    REF = 6
    LAMBDA = 7
    PICTURE = 8


# ---------------------------------------------------------------------------
# WASM module location
# ---------------------------------------------------------------------------


def _host_utc_offset(unix_seconds: int) -> int:
    """The local UTC offset in seconds at ``unix_seconds``, under the current
    ``TZ``. Never raises: an exception in a host import traps the module."""
    try:
        return int(time.localtime(unix_seconds).tm_gmtoff or 0)
    except (OverflowError, OSError, ValueError):
        return 0


def _locate_wasm() -> Path:
    """Return the on-disk path to ``formulon_capi.wasm``.

    Search order:
      1. ``packages/python/formulon/_wasm/formulon_capi.wasm`` -- the
         package-data location populated by ``make python-package``
         and shipped inside the wheel.
      2. ``$FORMULON_WASM_PATH`` -- explicit override for development.

    Raises:
      FileNotFoundError: when the WASM is not on disk in either
        location. The error message lists every path actually probed --
        always the bundled one, plus the ``FORMULON_WASM_PATH`` value
        when that variable was set.
    """
    here = Path(__file__).resolve().parent
    bundled = here / "_wasm" / "formulon_capi.wasm"
    if bundled.is_file():
        return bundled

    import os

    override = os.environ.get("FORMULON_WASM_PATH")
    if override:
        p = Path(override)
        if p.is_file():
            return p

    tried = [str(bundled)]
    if override:
        tried.append(f"{override} (from FORMULON_WASM_PATH)")
    raise FileNotFoundError(
        "failed to locate formulon_capi.wasm. "
        f"Tried: {', '.join(tried)}. "
        "Run `make python-package` to stage the artifact, install a "
        "wheel that ships it under formulon/_wasm/, or point "
        "FORMULON_WASM_PATH at an existing build."
    )


# ---------------------------------------------------------------------------
# WASM module / store wrapper
# ---------------------------------------------------------------------------


class _WasmInstance:
    """Owns a single ``wasmtime`` engine, store, and module instance.

    The instance is created lazily on first attribute access; subsequent
    Workbook creations reuse it. This trades cold-start latency for
    repeat-call speed and keeps the engine cache around for the life of
    the Python process.

    The store is `not` thread-safe (per the wasmtime-py docs); a single
    process-wide re-entrant ``_call_lock`` serialises every WASM invocation
    across all handles, and a host callback re-enters it on its own thread.
    It makes each call atomic against other threads, not a sequence of
    calls: the engine expects one owner thread per ``Workbook`` handle, and
    only the host result posts, the result-listener registration and the
    pending-call query are exempt.

    A ``wasmtime.Trap`` (an allocation failure, an assertion the engine
    compiles in, ...) aborts the WASM call that raised it partway through,
    which can leave shared state inside the one process-wide instance --
    the allocator's free list, a diagnostic buffer -- half-written. Once
    that happens this wrapper is poisoned: every further export call
    raises :class:`FormulonError` without touching WASM memory again,
    rather than risk operating on a corrupted module.
    """

    def __init__(self) -> None:
        self._engine: Optional[wasmtime.Engine] = None
        self._store: Optional[wasmtime.Store] = None
        self._instance: Optional[wasmtime.Instance] = None
        self._memory: Optional[wasmtime.Memory] = None
        self._exports: dict = {}
        self._export_wrappers: dict = {}
        self._init_lock = threading.Lock()
        self._call_lock = threading.RLock()
        self._last_diagnostic = threading.local()
        self._host_callers = threading.local()
        self._wasm_call_depth = threading.local()
        self._host_interrupt = threading.local()
        self._deferred_destroys: list = []
        self._host_dispatch = None
        self._poison_message: Optional[str] = None

    def _ensure(self) -> None:
        if self._instance is not None:
            return
        with self._init_lock:
            if self._instance is not None:
                return
            engine = wasmtime.Engine()
            store = wasmtime.Store(engine)

            # WASI: provide a minimal config. The engine never reads
            # files or stdin; stdout/stderr inherit so any diagnostic
            # libc calls (e.g. trap reasons) surface to the host.
            wasi = wasmtime.WasiConfig()
            wasi.inherit_stdout()
            wasi.inherit_stderr()
            store.set_wasi(wasi)

            wasm_path = _locate_wasm()
            module = wasmtime.Module.from_file(engine, str(wasm_path))

            linker = wasmtime.Linker(engine)
            linker.define_wasi()

            # Stub for env.emscripten_notify_memory_growth. emcc emits
            # this import even under STANDALONE_WASM; it is called on
            # memory.grow but the host has nothing useful to do with it.
            ty = wasmtime.FuncType([wasmtime.ValType.i32()], [])
            linker.define(
                store,
                "env",
                "emscripten_notify_memory_growth",
                wasmtime.Func(store, ty, lambda _i: None),
            )
            # The module reads the local time zone through this import, as
            # WASI has none: the local UTC offset in seconds at a Unix time.
            linker.define(
                store,
                "env",
                "formulon_host_utc_offset",
                wasmtime.Func(
                    store,
                    wasmtime.FuncType([wasmtime.ValType.i64()], [wasmtime.ValType.i32()]),
                    _host_utc_offset,
                ),
            )
            # Host calls, cancellations and user-data releases reach Python through this import.
            linker.define(
                store,
                "env",
                "formulon_host_invoke",
                wasmtime.Func(
                    store,
                    wasmtime.FuncType(
                        [
                            wasmtime.ValType.i32(),
                            wasmtime.ValType.i32(),
                            wasmtime.ValType.i64(),
                            wasmtime.ValType.i32(),
                        ],
                        [wasmtime.ValType.i32()],
                    ),
                    self._invoke_host_import,
                    access_caller=True,
                ),
            )
            # Iterative progress callbacks reach Python through this import.
            linker.define(
                store,
                "env",
                "formulon_progress_invoke",
                wasmtime.Func(
                    store,
                    wasmtime.FuncType(
                        [
                            wasmtime.ValType.i32(),
                            wasmtime.ValType.f64(),
                            wasmtime.ValType.i32(),
                            wasmtime.ValType.i32(),
                        ],
                        [wasmtime.ValType.i32()],
                    ),
                    self._invoke_progress_import,
                    access_caller=True,
                ),
            )

            instance = linker.instantiate(store, module)
            exports = dict(instance.exports(store).items())

            # Reactor init must run before any export is callable.
            init_fn = exports.get("_initialize")
            if init_fn is not None:
                init_fn(store)

            self._engine = engine
            self._store = store
            self._instance = instance
            self._memory = exports["memory"]
            self._exports = exports

    def _caller_slot(self) -> threading.local:
        """The active wasmtime ``Caller`` stack, lazy for object.__new__ test seams."""
        slot = self.__dict__.get("_host_callers")
        if slot is None:
            slot = threading.local()
            self._host_callers = slot
        if not hasattr(slot, "stack"):
            slot.stack = []
        return slot

    def _active_caller(self):
        stack = getattr(self._caller_slot(), "stack", ())
        return stack[-1] if stack else None

    def _wasm_depth_slot(self) -> threading.local:
        """Nested wasm export depth, also lazy for lightweight fake instances."""
        slot = self.__dict__.get("_wasm_call_depth")
        if slot is None:
            slot = threading.local()
            self._wasm_call_depth = slot
        return slot

    def _host_interrupt_slot(self) -> threading.local:
        slot = self.__dict__.get("_host_interrupt")
        if slot is None:
            slot = threading.local()
            self._host_interrupt = slot
        return slot

    @contextmanager
    def _host_call_scope(self):
        """Serialize WASM access and deliver queued cancellations after unlocking."""
        slot = self._host_interrupt_slot()
        pending = ()
        interrupt = None
        try:
            with self._call_lock:
                depth = getattr(slot, "lock_depth", 0)
                slot.lock_depth = depth + 1
                try:
                    yield
                finally:
                    slot.lock_depth = depth
                    if depth == 0:
                        pending = slot.__dict__.pop("cancels", ())
                        interrupt = slot.__dict__.pop("lock_interrupt", None)
        finally:
            # Every queued delivery runs; the first interrupt wins, as in _remember_host_scope_interrupt.
            for deliver in pending:
                try:
                    deliver()
                except BaseException as exc:
                    if interrupt is None:
                        interrupt = exc
            if interrupt is not None:
                raise interrupt

    def _queue_host_cancel(self, deliver: Callable[[], None]) -> None:
        # lock_depth counts _host_call_scope entries only: an export that can reach a host import
        # must run inside the scope, never under a bare call_lock, or delivery runs with the lock held.
        slot = self._host_interrupt_slot()
        if not getattr(slot, "lock_depth", 0):
            deliver()
            return
        if not hasattr(slot, "cancels"):
            slot.cancels = []
        slot.cancels.append(deliver)

    def _active_store(self):
        """Use the live Caller context during an import and the Store otherwise."""
        caller = self._active_caller()
        if caller is not None:
            return caller
        return self._store

    def _active_memory(self):
        """Refresh the exported memory handle for the current Caller operation."""
        caller = self._active_caller()
        if caller is not None:
            memory = caller.get("memory")
            if memory is not None:
                return memory
        return self._memory

    def _has_host_callback(self) -> bool:
        return bool(getattr(self._caller_slot(), "stack", ()))

    def _require_no_host_callback(self, label: str = "", *, allowed: bool = False) -> None:
        """Refuse workbook and worksheet methods during a host callback; ``label`` names the refused call.

        ``allowed`` lets a member a host function callback may use through; an iterative progress
        callback may use none.
        """
        slot = self._caller_slot()
        if getattr(slot, "progress", False):
            raise FormulonError(
                StatusCode.GRAPH_RECALC_REENTRANT,
                _call_message("cannot call a Workbook method from its iterative progress callback", label),
            )
        if slot.stack and not allowed:
            raise FormulonError(
                StatusCode.GRAPH_RECALC_REENTRANT,
                _call_message("cannot call a Workbook method from a host function callback", label),
            )

    def _remember_host_interrupt(self, exc: BaseException) -> None:
        """Save the first callback interrupt until the outer wasm export has returned."""
        slot = self._host_interrupt_slot()
        # First wins: a second interrupt during the same outermost export is dropped.
        if getattr(slot, "value", None) is None:
            slot.value = exc

    def _remember_host_scope_interrupt(self, exc: BaseException) -> None:
        """Re-raise a deferred callback interrupt once the current thread unlocks."""
        slot = self._host_interrupt_slot()
        if getattr(slot, "lock_interrupt", None) is None:
            slot.lock_interrupt = exc

    def _pending_host_interrupt(self) -> Optional[BaseException]:
        """The interrupt saved by an earlier callback of the running export, if any."""
        return getattr(self._host_interrupt_slot(), "value", None)

    def _defer_workbook_destroy(self, handle: int, registry: object) -> None:
        """Queue a workbook finalized during a callback for destroy after the outer export."""
        self.__dict__.setdefault("_deferred_destroys", []).append((handle, registry))

    def _drain_deferred_destroys(self) -> None:
        """Destroy queued workbooks once no export or callback is running on this thread."""
        if not self.__dict__.get("_deferred_destroys"):
            return
        if self._has_host_callback() or getattr(self._wasm_depth_slot(), "value", 0):
            return
        pending, self._deferred_destroys = self._deferred_destroys, []
        destroy = self._exports["fm_workbook_destroy"]
        for handle, registry in pending:
            try:
                self._call_or_poison(destroy, "fm_workbook_destroy", handle)
            except Exception:  # noqa: BLE001 -- a finalizer's deferred destroy must not raise.
                pass
            finally:
                if registry is not None:
                    registry.release_pending()

    def _raise_host_interrupt_if_ready(self) -> None:
        """Re-raise a callback interrupt only after the outermost C export returned."""
        slot = self._host_interrupt_slot()
        interrupt = getattr(slot, "value", None)
        if interrupt is None or self._has_host_callback() or getattr(self._wasm_depth_slot(), "value", 0):
            return
        slot.value = None
        raise interrupt

    def _invoke_host_import(self, caller, kind: int, record_id: int, token: int, call: int) -> int:
        """Dispatch one C host import while its Caller stays live."""
        # A call handle is an unsigned wasm32 address.
        return self._run_host_import(
            caller,
            "_dispatch_host_import",
            (kind, record_id, token, call & 0xFFFFFFFF),
            failed=int(StatusCode.BINDING_CALLBACK_EXCEPTION),
            progress=False,
        )

    def _invoke_progress_import(
        self, caller, iteration: int, max_residual: float, max_iterations: int, record_id: int
    ) -> int:
        """Run one iterative progress callback while its Caller stays live; a failure stops the solve."""
        return self._run_host_import(
            caller,
            "_dispatch_progress_import",
            (iteration & 0xFFFFFFFF, max_residual, max_iterations & 0xFFFFFFFF, record_id),
            failed=0,
            progress=True,
        )

    def _run_host_import(
        self, caller, dispatcher: str, args: Tuple[object, ...], *, failed: int, progress: bool
    ) -> int:
        """Run a ``_host_functions`` dispatcher for one import; ``failed`` answers an escaped exception.

        ``progress`` marks an iterative progress callback, which may call no member at all.
        """
        try:
            with self._host_call_scope():
                slot = self._caller_slot()
                stack = slot.stack
                prior_depth = len(stack)
                prior_progress = getattr(slot, "progress", False)
                try:
                    stack.append(caller)
                    slot.progress = progress
                    dispatchers = self.__dict__.setdefault("_host_dispatchers", {})
                    dispatch = dispatchers.get(dispatcher)
                    if dispatch is None:
                        from . import _host_functions

                        dispatch = dispatchers[dispatcher] = getattr(_host_functions, dispatcher)
                    return int(dispatch(*args))
                finally:
                    del stack[prior_depth:]
                    slot.progress = prior_progress
        except BaseException as exc:  # noqa: BLE001 -- Python exceptions cannot cross a Wasmtime import.
            if isinstance(exc, (KeyboardInterrupt, SystemExit)):
                try:
                    self._remember_host_interrupt(exc)
                except BaseException:  # noqa: BLE001 -- containment still takes priority if saving fails.
                    pass
            return failed

    # ----- raw export accessor --------------------------------------------
    def _call_or_poison(self, fn, name: str, *args):
        """Invoke a raw WASM export, converting a poisoned instance or a
        fresh ``wasmtime.Trap`` into :class:`FormulonError`.

        Shared by ``__getattr__``'s ``_wrapped`` closure and by
        :meth:`alloc` / :meth:`free`, which call ``malloc`` / ``free``
        directly rather than through a named export lookup. The caller
        must already hold ``_call_lock``.
        """
        self._require_no_host_callback(allowed=name in _HOST_CALLBACK_ALLOWED_EXPORTS)
        if self._poison_message is not None:
            raise FormulonError(StatusCode.INTERNAL_ERROR, self._poison_message)
        depth_slot = self._wasm_depth_slot()
        depth = getattr(depth_slot, "value", 0)
        depth_slot.value = depth + 1
        try:
            return fn(self._active_store(), *args)
        except wasmtime.Trap as trap:
            # The call aborted partway through; the module's shared state
            # (allocator, diagnostic buffers) is no longer trustworthy.
            # Poison the instance so every later call, on this or any
            # other Workbook, fails the same way instead of running
            # against it.
            self._poison_message = str(trap)
            error = FormulonError(StatusCode.INTERNAL_ERROR, self._poison_message)
            error.__cause__ = trap
            # The outermost export re-raises a pending interrupt rather than losing it to the trap.
            interrupt_slot = self._host_interrupt_slot()
            interrupt = getattr(interrupt_slot, "value", None)
            if interrupt is not None and depth == 0 and not self._has_host_callback():
                interrupt_slot.value = None
                raise interrupt from error
            raise error
        finally:
            depth_slot.value = depth

    def __getattr__(self, name: str):
        self._ensure()
        with self._call_lock:
            # A few diagnostics tests construct this small wrapper with
            # object.__new__ so they can inject fake exports. Keep the lazy
            # default here as well as in __init__ for that supported seam.
            wrappers = self.__dict__.setdefault("_export_wrappers", {})
            cached = wrappers.get(name)
            if cached is not None:
                return cached
            fn = self._exports.get(name)
            if fn is None:
                raise AttributeError(f"WASM export '{name}' not found")
            captures_diagnostics = name in _STATUS_RETURNING_EXPORTS
            captures_parse_error = name != "fm_get_last_parse_error"
            parse_slot = self._parse_error_slot()

            # Wrap so the caller can use a ctypes-like call syntax. Cache the
            # wrapper: besides avoiding a closure allocation on every lookup,
            # this makes every call share the same poison and diagnostics
            # trampoline for the life of this module instance.
            def _wrapped(*args):
                with self._host_call_scope():
                    if captures_diagnostics:
                        # The C ABI's diagnostic buffers are thread-local in
                        # the engine, but this WASM instance has no pthreads.
                        # Keep a Python-side snapshot per caller and clear it
                        # before every status-returning call so success cannot
                        # leave a previous failure pending.
                        self._last_diagnostic.value = None
                        parse_slot.value = None
                    result = self._call_or_poison(fn, name, *args)
                    if captures_diagnostics:
                        # Nested host calls may have captured their own diagnostics.
                        self._last_diagnostic.value = None
                        parse_slot.value = None
                    # Only status-returning exports are allowed to populate
                    # the snapshot. Counts, indices, and pointers are all
                    # i32 in WASM and must never be mistaken for a failure
                    # status.
                    if captures_diagnostics and result != 0:
                        message_fn = self._exports.get("fm_get_last_error_message")
                        context_fn = self._exports.get("fm_get_last_error_context")
                        if message_fn is not None and context_fn is not None:
                            self._last_diagnostic.value = (
                                result,
                                self._read_cstr_unlocked(self._call_or_poison(message_fn, "fm_get_last_error_message")),
                                self._read_cstr_unlocked(self._call_or_poison(context_fn, "fm_get_last_error_context")),
                            )
                        if captures_parse_error and _SYNTAX_STATUS_FIRST <= result <= _SYNTAX_STATUS_LAST:
                            parse_slot.value = (result, self._read_parse_error_unlocked())
                    self._drain_deferred_destroys()
                    self._raise_host_interrupt_if_ready()
                    return result

            # Tracebacks and reprs name the C ABI entry point, not this
            # binding-internal closure.
            _wrapped.__name__ = name
            _wrapped.__qualname__ = name
            wrappers[name] = _wrapped
            return _wrapped

    # ----- memory primitives ----------------------------------------------
    @property
    def store(self) -> Union[wasmtime.Store, wasmtime.Caller]:
        self._ensure()
        store = self._active_store()
        assert store is not None
        return store

    @property
    def memory(self) -> wasmtime.Memory:
        self._ensure()
        memory = self._active_memory()
        assert memory is not None
        return memory

    @property
    def call_lock(self) -> threading.RLock:
        return self._call_lock

    def read_bytes(self, ptr: int, length: int) -> bytes:
        """Copy ``length`` bytes from WASM memory starting at ``ptr``.

        Takes ``_call_lock`` for the duration of the read: the
        wasmtime ``Store`` is not thread-safe, so a concurrent WASM
        call on another thread (which can grow linear memory) must not
        race with this read.
        """
        self._ensure()
        with self._call_lock:
            memory = self._active_memory()
            store = self._active_store()
            assert memory is not None
            return bytes(memory.read(store, ptr, ptr + length))

    def write_bytes(self, ptr: int, data: Union[bytes, bytearray]) -> None:
        """Write ``data`` into WASM memory starting at ``ptr``.

        Takes ``_call_lock`` for the same reason as :meth:`read_bytes`.
        """
        self._ensure()
        with self._call_lock:
            memory = self._active_memory()
            store = self._active_store()
            assert memory is not None
            memory.write(store, data, ptr)

    def read_u32(self, ptr: int) -> int:
        return struct.unpack("<I", self.read_bytes(ptr, 4))[0]

    def read_i32(self, ptr: int) -> int:
        return struct.unpack("<i", self.read_bytes(ptr, 4))[0]

    def read_f64(self, ptr: int) -> float:
        return struct.unpack("<d", self.read_bytes(ptr, 8))[0]

    def read_cstr(self, ptr: int) -> str:
        """Decode a NUL-terminated UTF-8 C string from ``ptr``.

        Returns the empty string when ``ptr`` is 0. The memory/instance
        check happens before taking ``_call_lock``; the scan itself is
        delegated to the unlocked helper while the lock is held so a
        concurrent WASM call cannot grow memory mid-read.
        """
        if ptr == 0:
            return ""
        self._ensure()
        with self._call_lock:
            return self._read_cstr_unlocked(ptr)

    def read_optional_cstr(self, ptr: int) -> Optional[str]:
        """Decode a C string like :meth:`read_cstr`; ``None`` when ``ptr`` is 0 (an absent string)."""
        return None if ptr == 0 else self.read_cstr(ptr)

    def _read_cstr_unlocked(self, ptr: int) -> str:
        """Decode a C string while the caller already owns ``_call_lock``."""
        if ptr == 0:
            return ""
        chunks: list[bytes] = []
        offset = ptr
        memory = self._active_memory()
        store = self._active_store()
        assert memory is not None
        mem_len = memory.data_len(store)
        while offset < mem_len:
            end = min(offset + 256, mem_len)
            buf = bytes(memory.read(store, offset, end))
            nul = buf.find(b"\x00")
            if nul >= 0:
                chunks.append(buf[:nul])
                break
            chunks.append(buf)
            offset = end
        return b"".join(chunks).decode("utf-8", errors="replace")

    def last_diagnostic(self, status: int) -> Tuple[str, str]:
        """Take the diagnostic captured for ``status`` once, if any.

        A missing or mismatched snapshot is deliberately not filled by
        reading the shared WASM diagnostic exports: doing so would race a
        later call and would make non-status APIs look like failures.
        """
        snapshot = getattr(self._last_diagnostic, "value", None)
        self._last_diagnostic.value = None
        if snapshot is not None and snapshot[0] == status:
            return snapshot[1], snapshot[2]
        return "", ""

    def _read_parse_error_unlocked(self) -> Optional[ParseError]:
        """Read ``fm_get_last_parse_error`` while the caller owns ``_call_lock``.

        The engine clears the record on the next ``fm_*`` call, so it is read
        in the failing call's critical section.
        """
        getter = self._exports.get("fm_get_last_parse_error")
        if getter is None:
            return None
        ptr = self._call_or_poison(self._exports["malloc"], "malloc", 4 + PARSE_ERROR.size)
        if ptr == 0:
            return None
        try:
            # One block: the `out_present` slot, then the record.
            memory = self._active_memory()
            store = self._active_store()
            assert memory is not None
            memory.write(store, bytes(4) + bytes(PARSE_ERROR.blank()), ptr)
            if self._call_or_poison(getter, "fm_get_last_parse_error", ptr, ptr + 4) != 0:
                return None
            memory = self._active_memory()
            store = self._active_store()
            assert memory is not None
            raw = bytes(memory.read(store, ptr, ptr + 4 + PARSE_ERROR.size))
        finally:
            self._call_or_poison(self._exports["free"], "free", ptr)
        if struct.unpack_from("<i", raw, 0)[0] == 0:
            return None
        raw = raw[4:]
        d = PARSE_ERROR.unpack_from(raw)
        return ParseError(_enum(ParseErrorCode, d["code"]), d["start_cp"], d["end_cp"], d["line"], d["column_cp"])

    def _parse_error_slot(self) -> threading.local:
        # Lazy for the same seam as `_export_wrappers`: tests build this
        # wrapper with object.__new__.
        return self.__dict__.setdefault("_last_parse_error", threading.local())

    def last_parse_error(self, status: int) -> Optional[ParseError]:
        """Take the parse error captured for ``status`` once, if any."""
        slot = self._parse_error_slot()
        snapshot = getattr(slot, "value", None)
        slot.value = None
        if snapshot is not None and snapshot[0] == status:
            return snapshot[1]
        return None

    def alloc(self, size: int) -> int:
        """Allocate ``size`` bytes in WASM memory; return the pointer.

        Raises:
          OutOfMemoryError: when the WASM-side allocator returns NULL.
        """
        if size <= 0:
            return 0
        self._ensure()
        with self._call_lock:
            ptr = self._call_or_poison(self._exports["malloc"], "malloc", size)
        if ptr == 0:
            raise FormulonError(
                StatusCode.OUT_OF_MEMORY,
                _call_message("not enough memory for the workbook"),
                f"part=heap requested={size}",
            )
        return ptr

    def free(self, ptr: int) -> None:
        if ptr == 0:
            return
        self._ensure()
        with self._call_lock:
            self._call_or_poison(self._exports["free"], "free", ptr)


# ---------------------------------------------------------------------------
# Module-level singleton + thin compatibility shim
# ---------------------------------------------------------------------------


LIB = _WasmInstance()


def decode_cstr(ptr_or_bytes) -> str:
    """Backwards-compat shim for :class:`formulon._workbook.FormulonError`.

    Accepts either an int WASM pointer (decoded via :class:`LIB`) or a
    bytes object (legacy ctypes path). Returns the empty string when
    the input is ``None``, ``0``, or empty.
    """
    if ptr_or_bytes is None:
        return ""
    if isinstance(ptr_or_bytes, bytes):
        return ptr_or_bytes.decode("utf-8", errors="replace")
    if isinstance(ptr_or_bytes, int):
        return LIB.read_cstr(ptr_or_bytes)
    raise TypeError(f"decode_cstr: unexpected type {type(ptr_or_bytes).__name__}")
