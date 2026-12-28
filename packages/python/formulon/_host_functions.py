"""Host-function records, registration and callback marshalling."""

from __future__ import annotations

import decimal
import inspect
import itertools
import logging
import math
import numbers
import weakref
from dataclasses import dataclass, field
from enum import Enum, IntEnum
from typing import Callable, Dict, List, Literal, Optional, Protocol, Sequence, Union

from . import _structs as S
from ._c import LIB, FormulonError, ValueKind, _call_message, _enum, _sint, _uint, fm_value_t_size
from ._sheet import CellValueInput, _value_of_input
from ._status import StatusCode
from ._workbook import (
    CellAddress,
    CellRect,
    ErrorCode,
    NativeValue,
    SheetRect,
    Value,
    _ArgScope,
    _argument_message,
    _check,
    _read_count,
    _require_bool,
    _tristate_default,
    _write_value_input,
    to_native,
)

__all__ = [
    "HostParamKind",
    "HostFunctionMode",
    "HostParam",
    "HostParamInput",
    "HostFunction",
    "HostFunctionInput",
    "HostCaller",
    "HostArea",
    "HostReference",
    "HostCall",
    "HostFunctionCallback",
    "IterativeProgressCallback",
    "Omitted",
    "OMITTED",
]


class HostParamKind(IntEnum):
    """How a declared host-function parameter receives its formula argument."""

    VALUE = 0
    ARRAY = 1
    REFERENCE = 2


class HostFunctionMode(IntEnum):
    """How a host function supplies its result."""

    SYNC = 0
    ASYNC = 1
    STREAM = 2


@dataclass(frozen=True)
class HostParam:
    """Parameter metadata read from a registered host function."""

    #: The parameter name shown in function metadata.
    name: str
    #: The description, or ``None`` when absent.
    description: Optional[str]
    #: How the parameter receives its formula argument.
    kind: HostParamKind
    #: Whether the formula argument may be omitted.
    optional: bool


@dataclass
class HostParamInput:
    """A parameter declaration supplied when registering a host function. A field given as ``None`` takes its
    default."""

    #: The parameter name shown in function metadata.
    name: str
    #: The description shown in function metadata, or ``None`` when absent.
    description: Optional[str] = None
    #: How the function receives this argument; omitted means ``VALUE``.
    kind: HostParamKind = HostParamKind.VALUE
    #: Whether the argument may be omitted; omitted or ``None`` means required.
    optional: Optional[bool] = None


@dataclass(frozen=True)
class HostFunction:
    """Metadata returned for one registered host function."""

    #: The name exactly as registered.
    name: str
    #: The description, or ``None`` when absent.
    description: Optional[str]
    #: Parameter metadata in formula order.
    params: List[HostParam]
    #: Number of trailing parameters that repeat as a group.
    repeating_count: int
    #: The smallest accepted formula argument count.
    min_arity: int
    #: The greatest accepted formula argument count.
    max_arity: int
    #: Whether the function runs on every recalculation pass.
    recalc_always: bool
    #: How the function supplies results.
    mode: HostFunctionMode


@dataclass
class HostFunctionInput:
    """Metadata supplied to :meth:`Workbook.add_host_function`. A field given as ``None`` takes its default."""

    #: The function name used in formulas: a valid defined name (1 to 255 UTF-16 units) that opens with neither
    #: ``_`` nor U+FF3F, holds none of ``?``, ``\``, U+FF1F, U+FF3C and U+FEFF, and that no locale reads as a cell
    #: reference. Identity folds case, width and kana type, treats NFC and NFD spellings as one name and keeps
    #: accents significant.
    name: str
    #: The description shown in function metadata, or ``None`` when absent; an empty string is refused with
    #: ``StatusCode.INVALID_ARGUMENT``.
    description: Optional[str] = None
    #: Parameter declarations in formula order.
    params: Sequence[Union[HostParamInput, HostParam]] = field(default_factory=list)
    #: Number of trailing parameters that repeat as a group; omitted means zero.
    repeating_count: int = 0
    #: Whether formulas using the function recalculate on every pass; omitted means false.
    recalc_always: Optional[bool] = None
    #: How the function supplies results; omitted means ``SYNC``. Only ``SYNC`` permits ``recalc_always=True``.
    mode: HostFunctionMode = HostFunctionMode.SYNC


@dataclass(frozen=True)
class HostCaller:
    """The stored formula cell that caused a host-function callback."""

    #: The zero-based sheet position.
    sheet_index: int
    #: The formula cell address.
    cell: CellAddress


@dataclass(frozen=True)
class HostArea:
    """One sheet area passed through a reference parameter."""

    #: The sheet and inclusive cell rectangle named by the reference.
    range: SheetRect
    #: The worksheet name.
    sheet_name: str
    #: Values in row order; a whole-axis reference contains its populated head.
    values: List[List[NativeValue]]


@dataclass(frozen=True)
class HostReference:
    """The ordered areas of one reference argument."""

    #: Reference areas in formula order.
    areas: List[HostArea]


class HostCall:
    """The context supplied as the first argument to a host callback."""

    def __init__(self, caller: Optional[HostCaller]) -> None:
        self._caller = caller
        self._record: Optional[weakref.ReferenceType[_HostRegistration]] = None
        self._mode = HostFunctionMode.SYNC
        self._date1904 = False
        self._token = 0
        self._accepts_posts = False
        self._future: object = None
        self._cancel_listener: Optional[Callable[[], None]] = None
        self._cancelled = False
        self._cancel_queued = False
        self._cancel_closed = False

    @property
    def caller(self) -> Optional[HostCaller]:
        """The stored formula caller of a SYNC call; ``None`` for non-cell evaluation contexts and always for ASYNC
        and STREAM calls."""
        return self._caller

    def emit(self, value: _HostResult) -> None:
        """Post a partial STREAM value for the next recalculation.

        Only the latest partial accepted before a recalculation is published. An invalid
        value raises without posting, even after the stream ends. A valid value has no
        effect after the stream ends or is cancelled.

        Raises:
          TypeError: when ``value`` is not convertible or a grid is not rectangular.
          InvalidArgumentError: when a grid exceeds the Excel row or column limit.
          SecurityError: with ``StatusCode.SECURITY_RESOURCE_LIMIT`` when a grid exceeds the
            engine element limit.
          BindingError: with ``StatusCode.BINDING_UTF8ENCODING_ERROR`` when text holds a lone
            surrogate; the engine refuses it, so this is raised only while the stream is open,
            and the stream stays open.
          FormulonError: with ``StatusCode.PRECONDITION_FAILED`` outside a STREAM call.
        """
        self._require_stream()
        with LIB._host_call_scope():
            # The value is validated before the staleness check; the post itself checks it.
            _check(self._post_result(value, final=False, label="HostCall.emit value", path="value"))

    def end(self) -> None:
        """End a STREAM, retaining its last value (or ``#BUSY!`` before any value).

        Calls after the stream ends or is cancelled have no effect.

        Raises:
          FormulonError: with ``StatusCode.PRECONDITION_FAILED`` outside a STREAM call.
        """
        self._require_stream()
        with LIB._host_call_scope():
            record = self._pending()
            if record is not None:
                status = LIB.fm_workbook_post_host_result_value(record.handle, self._token, 0, 1)
                _check(self._finish_post(record, status, final=True))

    def set_cancel_listener(self, listener: Optional[Callable[[], None]]) -> None:
        """Replace the ASYNC or STREAM cancellation listener, or clear it with ``None``.

        The listener runs at most once, outside the workbook lock, on the thread delivering
        cancellation. With no listener, a future's callable ``cancel()`` is used. Workbook
        garbage collection delivers neither.

        Raises:
          FormulonError: with ``StatusCode.PRECONDITION_FAILED`` on a SYNC call, checked
            before ``listener``.
          TypeError: when ``listener`` is neither callable nor ``None``.
        """
        if self._mode == HostFunctionMode.SYNC:
            raise self._wrong_mode("requires an ASYNC or STREAM host call")
        if listener is not None and not callable(listener):
            raise TypeError(_argument_message("listener", "must be callable or None"))
        with LIB._host_call_scope():
            if not self._cancel_closed:
                self._cancel_listener = listener
                if self._cancelled:
                    self._queue_cancel()

    def _require_stream(self) -> None:
        if self._mode != HostFunctionMode.STREAM:
            raise self._wrong_mode("requires a STREAM host call")

    def _wrong_mode(self, constraint: str) -> FormulonError:
        return FormulonError(StatusCode.PRECONDITION_FAILED, _call_message(constraint))

    def _start(self, call: int, record: _HostRegistration) -> None:
        with _ArgScope() as scope:
            out = scope.alloc(8)
            _check(LIB.fm_host_call_create_token(call, out))
            self._token = int.from_bytes(LIB.read_bytes(out, 8), "little")
        record.calls[self._token] = self
        self._accepts_posts = True

    def _pending(self) -> Optional[_HostRegistration]:
        record = self._record() if self._accepts_posts and self._record is not None else None
        if record is not None and record.handle and record.calls.get(self._token) is self:
            return record
        return None

    def _finish_post(self, record: _HostRegistration, status: int, *, final: bool) -> int:
        if status == StatusCode.NOT_FOUND:
            # Native cancellation may be queued for delivery at the end of this recalc.
            self._accepts_posts = False
            return int(StatusCode.OK)
        if status == StatusCode.OK and final:
            record.calls.pop(self._token, None)
            self._accepts_posts = False
            self._close_cancel()
        return status

    def _post_result(self, value: object, *, final: bool, label: str, path: str) -> int:
        def post_scalar(ptr: int) -> int:
            record = self._pending()
            if record is None:
                return int(StatusCode.OK)
            status = LIB.fm_workbook_post_host_result_value(record.handle, self._token, ptr, 1 if final else 0)
            return self._finish_post(record, status, final=final)

        def post_array(rows: int, columns: int, ptr: int) -> int:
            record = self._pending()
            if record is None:
                return int(StatusCode.OK)
            status = LIB.fm_workbook_post_host_result_array(
                record.handle, self._token, _uint(rows, "rows"), _uint(columns, "columns"), ptr, 1 if final else 0
            )
            return self._finish_post(record, status, final=final)

        return _write_callback_result(
            value, date1904=self._date1904, label=label, path=path, scalar=post_scalar, array=post_array
        )

    def _post_failure(self, exc: BaseException) -> None:
        if isinstance(exc, (KeyboardInterrupt, SystemExit)):
            if LIB._has_host_callback():
                LIB._remember_host_interrupt(exc)
            else:
                LIB._remember_host_scope_interrupt(exc)
        # User code (str of the exception) runs before the lock is taken.
        text = _exception_message(exc, fallback="") or None
        # A failed post is logged, as a throwing cancel listener is, rather than raised into the
        # future's callback machinery; the log runs after unlocking, before a deferred interrupt.
        failures: List[Exception] = []
        try:
            with LIB._host_call_scope(), _ArgScope() as scope:
                try:
                    message = scope.opt_cstr(text, path="message")
                    record = self._pending()
                    if record is not None:
                        status = LIB.fm_workbook_post_host_failure(record.handle, self._token, message)
                        try:
                            _check(self._finish_post(record, status, final=True))
                        except Exception as error:
                            if not message:
                                raise
                            failures.append(error)
                            # The engine's default diagnostic still ends a call whose message was refused.
                            status = LIB.fm_workbook_post_host_failure(record.handle, self._token, 0)
                            _check(self._finish_post(record, status, final=True))
                except Exception as error:
                    failures.append(error)
        finally:
            for failure in failures:
                _log_callback_error("host function settlement failed", failure)

    def _settle(self, future: _HostFuture) -> None:
        with LIB._host_call_scope():
            if not self._pending():
                return
        # result() runs user code, so it is never called under the lock.
        try:
            result = future.result()
        except BaseException as exc:
            self._post_failure(exc)
            return
        failure: Optional[BaseException] = None
        with LIB._host_call_scope():
            if self._pending():
                try:
                    label = _CALLBACK_RESULT_LABEL
                    _check(self._post_result(result, final=True, label=label, path=label))
                except BaseException as exc:
                    failure = exc
        if failure is not None:
            self._post_failure(failure)

    def _close_cancel(self) -> None:
        self._cancel_closed = True
        self._cancel_listener = None
        self._future = None

    def _cancel(self, *, gc_only: bool) -> None:
        self._cancelled = True
        if gc_only:
            self._close_cancel()
        else:
            self._queue_cancel()

    def _queue_cancel(self) -> None:
        if not self._cancel_queued and not self._cancel_closed:
            self._cancel_queued = True
            LIB._queue_host_cancel(self._deliver_cancel)

    def _deliver_cancel(self) -> None:
        # Failures are logged; KeyboardInterrupt and SystemExit propagate to _host_call_scope,
        # which keeps the first one, as _remember_host_scope_interrupt does.
        default = None
        try:
            with LIB._host_call_scope():
                future = self._future
                if self._cancel_listener is not None or future is None:
                    listener = self._take_cancel_listener()
                    future = None
            if future is not None:
                try:
                    default = getattr(future, "cancel", None)
                except Exception as exc:
                    _log_callback_error("host function cancellation failed", exc)
                with LIB._host_call_scope():
                    listener = self._take_cancel_listener(default)
            if listener is not None:
                listener()
        except Exception as exc:
            _log_callback_error("host function cancellation failed", exc)
        finally:
            # An interrupt before the listener was taken must not leave the delivery marked as queued.
            self._cancel_queued = False

    def _take_cancel_listener(self, default: object = None) -> Optional[Callable[[], None]]:
        self._cancel_queued = False
        listener = self._cancel_listener
        if listener is None and callable(default):
            listener = default
        if listener is not None:
            self._close_cancel()
        else:
            self._future = None
        return listener


class _OmittedType(Enum):
    """Enum type backing the singleton :data:`OMITTED` sentinel."""

    OMITTED = "OMITTED"

    def __repr__(self) -> str:
        return "formulon.OMITTED"


#: Sentinel passed for an omitted formula argument.
OMITTED: Literal[_OmittedType.OMITTED] = _OmittedType.OMITTED
#: Annotation type of :data:`OMITTED`.
Omitted = Literal[_OmittedType.OMITTED]

_HostResult = Union[CellValueInput, List[List[CellValueInput]]]


class _HostFuture(Protocol):
    def add_done_callback(self, callback: Callable[[_HostFuture], None], /) -> object: ...

    def result(self) -> _HostResult: ...


#: A host callback: receives a :class:`HostCall`, then one argument per declared parameter (:data:`OMITTED` when
#: omitted, ``None`` when blank) and any repeating arguments, and returns a scalar or a list of equal-length row
#: lists. ASYNC may return a future; STREAM returns ``None`` and posts via :class:`HostCall`.
#: A blank result reads as ``0``. A raised exception gives ``#VALUE!`` and a ``formulon`` log entry.
HostFunctionCallback = Callable[..., Union[_HostResult, _HostFuture]]

#: An iterative progress callback: receives the 1-based iteration number, the maximum residual of that sweep and
#: the configured iteration count. A falsy return other than ``None`` stops the solve; ``None`` or a truthy one
#: continues. Raising also stops it, and the call that ran the solve raises that same exception.
IterativeProgressCallback = Callable[[int, float, int], Optional[bool]]


_ARG_VALUE = 0
_ARG_ARRAY = 1
_ARG_REFERENCE = 2
_ARG_OMITTED = 3
_MAX_ROWS = 1 << 20
_MAX_COLUMNS = 1 << 14
# @limit: engine
_MAX_RESULT_ELEMENTS = 1 << 24
# @limit: excel
_MAX_PARAMS = 255
_U32_MAX = (1 << 32) - 1
# Import kinds shared with the WASM trampoline.
_HOST_IMPORT_CALL = 0
_HOST_IMPORT_RELEASE = 1
_HOST_IMPORT_CANCEL = 2
_HOST_IMPORT_PROGRESS = 3
# Opens a refused callback or settled-future result, as the JS bridge labels it.
_CALLBACK_RESULT_LABEL = "host function callback result"

# Workbook methods and import dispatch already hold LIB.call_lock. The
# dispatch table must not keep a callback that captures its Workbook alive.
_record_ids = itertools.count(1)
_registries_by_id: weakref.WeakValueDictionary[int, _HostRegistry] = weakref.WeakValueDictionary()


def _invalid_argument(path: str, constraint: str, value: object) -> FormulonError:
    return FormulonError(StatusCode.INVALID_ARGUMENT, _argument_message(path, constraint), f"{path}={value}")


def _host_text(value: object, field_name: str) -> str:
    if not isinstance(value, str):
        raise TypeError(_argument_message(field_name, "must be a string"))
    return value


def _optional_text(value: object, field_name: str) -> Optional[str]:
    if value is None:
        return None
    return _host_text(value, field_name)


def _strict_bool_or_none(value: object, field_name: str) -> Optional[bool]:
    if value is None:
        return None
    return _require_bool(value, field_name)


def _enum_input(value: object, field_name: str, enum: type[IntEnum]) -> IntEnum:
    if isinstance(value, bool) or not isinstance(value, int):
        raise TypeError(_argument_message(field_name, f"must be a {enum.__name__}"))
    try:
        return enum(value)
    except ValueError:
        raise _invalid_argument(field_name, f"is not a {enum.__name__}", value) from None


def _validate_registration(
    input: object,
) -> tuple[str, Optional[str], list[tuple[str, Optional[str], int, bool]], int, Optional[bool], HostFunctionMode]:
    if not isinstance(input, (HostFunctionInput, HostFunction)):
        raise TypeError(_argument_message("input", "must be a HostFunctionInput or HostFunction"))

    name = _host_text(input.name, "input.name")
    description = _optional_text(input.description, "input.description")
    declared = () if input.params is None else input.params
    if isinstance(declared, (str, bytes)) or not isinstance(declared, Sequence):
        raise TypeError(_argument_message("input.params", "must be a sequence"))
    if len(declared) > _MAX_PARAMS:
        raise _invalid_argument("input.params", f"must contain at most {_MAX_PARAMS} parameters", len(declared))

    params: list[tuple[str, Optional[str], int, bool]] = []
    for index, param in enumerate(declared):
        path = f"input.params[{index}]"
        if not isinstance(param, (HostParamInput, HostParam)):
            raise TypeError(_argument_message(path, "must be a HostParamInput or HostParam"))
        param_name = _host_text(param.name, f"{path}.name")
        param_description = _optional_text(param.description, f"{path}.description")
        given_kind = HostParamKind.VALUE if param.kind is None else param.kind
        kind = _enum_input(given_kind, f"{path}.kind", HostParamKind)
        optional = _strict_bool_or_none(param.optional, f"{path}.optional")
        params.append((param_name, param_description, kind, bool(optional)))

    given_count = 0 if input.repeating_count is None else input.repeating_count
    repeating_count = _uint(given_count, "input.repeating_count", bits=64)
    if repeating_count > _U32_MAX:
        raise _invalid_argument("input.repeating_count", "exceeds the number of parameters", repeating_count)
    recalc_always = _strict_bool_or_none(input.recalc_always, "input.recalc_always")
    given_mode = HostFunctionMode.SYNC if input.mode is None else input.mode
    mode = HostFunctionMode(_enum_input(given_mode, "input.mode", HostFunctionMode))
    return name, description, params, repeating_count, recalc_always, mode


def _host_function_from(d: dict[str, int]) -> HostFunction:
    """Decode one ``HOST_FUNCTION_INFO`` record and its parameter records."""
    params_ptr = d["params"]
    params_count = d["params_count"]
    params: List[HostParam] = []
    for index in range(params_count):
        param = S.HOST_PARAM.unpack(LIB, params_ptr + index * S.HOST_PARAM.size)
        params.append(
            HostParam(
                name=LIB.read_cstr(param["name"]),
                description=LIB.read_optional_cstr(param["description"]),
                kind=_enum(HostParamKind, param["kind"]),
                optional=bool(param["optional"]),
            )
        )
    return HostFunction(
        name=LIB.read_cstr(d["name"]),
        description=LIB.read_optional_cstr(d["description"]),
        params=params,
        repeating_count=d["repeating_count"],
        min_arity=d["min_arity"],
        max_arity=d["max_arity"],
        recalc_always=bool(d["recalc_always"]),
        mode=_enum(HostFunctionMode, d["mode"]),
    )


def _read_caller(call: int) -> Optional[HostCaller]:
    with _ArgScope() as scope:
        present = scope.out_ptr()
        out = scope.struct(S.HOST_CALLER_INFO)
        _check(LIB.fm_host_call_get_caller(call, present, out))
        if not LIB.read_u32(present):
            return None
        caller = S.HOST_CALLER_INFO.unpack(LIB, out)
    return HostCaller(
        sheet_index=caller["sheet_index"],
        cell=CellAddress(row=caller["cell"]["row"], col=caller["cell"]["col"]),
    )


def _read_value_grid(
    read_value: Callable[[int], int], rows: int, columns: int, value_ptr: int
) -> List[List[NativeValue]]:
    """Read ``rows`` x ``columns`` values in row-major order.

    ``read_value(index)`` fills ``value_ptr`` with the value at ``index``.
    """
    values: List[List[NativeValue]] = []
    value_index = 0
    for _row in range(rows):
        row: List[NativeValue] = []
        for _column in range(columns):
            _check(read_value(value_index))
            row.append(to_native(Value._from_wasm(value_ptr)))
            value_index += 1
        values.append(row)
    return values


def _read_area(call: int, arg_index: int, area_index: int, value_ptr: int) -> HostArea:
    with _ArgScope() as scope:
        out = scope.struct(S.HOST_AREA_INFO)
        _check(
            LIB.fm_host_call_get_arg_area_at(
                call,
                _uint(arg_index, "arg_index", bits=64, role="position"),
                _uint(area_index, "area_index", bits=64, role="position"),
                out,
            )
        )
        info = S.HOST_AREA_INFO.unpack(LIB, out)
        host_range = SheetRect(
            sheet=info["range"]["sheet_index"],
            rect=CellRect(**info["range"]["rect"]),
        )
        values = _read_value_grid(
            lambda value_index: LIB.fm_host_call_get_arg_area_value_at(
                call,
                _uint(arg_index, "arg_index", bits=64, role="position"),
                _uint(area_index, "area_index", bits=64, role="position"),
                _uint(value_index, "value_index", bits=64, role="position"),
                value_ptr,
            ),
            info["rows"],
            info["columns"],
            value_ptr,
        )
    return HostArea(range=host_range, sheet_name=LIB.read_cstr(info["sheet_name"]), values=values)


def _read_argument(call: int, arg_index: int, value_ptr: int) -> Union[NativeValue, HostReference, Omitted]:
    with _ArgScope() as scope:
        kind_out = scope.out_ptr()
        _check(LIB.fm_host_call_get_arg_kind(call, _uint(arg_index, "arg_index", bits=64, role="position"), kind_out))
        kind = LIB.read_i32(kind_out)

    if kind == _ARG_OMITTED:
        return OMITTED
    if kind == _ARG_REFERENCE:
        area_count = _read_count(
            LIB.fm_host_call_get_arg_area_count, call, _uint(arg_index, "arg_index", bits=64, role="position")
        )
        return HostReference(
            areas=[_read_area(call, arg_index, area_index, value_ptr) for area_index in range(area_count)]
        )
    if kind not in (_ARG_VALUE, _ARG_ARRAY):
        raise RuntimeError(f"unknown host argument kind {kind}")

    with _ArgScope() as scope:
        rows_out = scope.out_ptr()
        columns_out = scope.out_ptr()
        _check(
            LIB.fm_host_call_get_arg_dimensions(
                call, _uint(arg_index, "arg_index", bits=64, role="position"), rows_out, columns_out
            )
        )
        rows = LIB.read_u32(rows_out)
        columns = LIB.read_u32(columns_out)
        value_count = _read_count(
            LIB.fm_host_call_get_arg_value_count, call, _uint(arg_index, "arg_index", bits=64, role="position")
        )
        if rows * columns != value_count:
            raise RuntimeError("host argument dimensions do not match its value count")
        if kind == _ARG_VALUE:
            if value_count != 1:
                raise RuntimeError("VALUE host argument must carry one value")
            _check(
                LIB.fm_host_call_get_arg_value_at(
                    call, _uint(arg_index, "arg_index", bits=64, role="position"), 0, value_ptr
                )
            )
            return to_native(Value._from_wasm(value_ptr))
        return _read_value_grid(
            lambda value_index: LIB.fm_host_call_get_arg_value_at(
                call,
                _uint(arg_index, "arg_index", bits=64, role="position"),
                _uint(value_index, "value_index", bits=64, role="position"),
                value_ptr,
            ),
            rows,
            columns,
            value_ptr,
        )


def _callback_scalar_value(value: object, *, date1904: bool, path: str) -> Value:
    """The :class:`Value` a callback result element ``value`` (named ``path`` in a refusal) posts."""
    if isinstance(value, bool):
        return _value_of_input(value, date1904=date1904, path=path)
    if isinstance(value, (numbers.Real, decimal.Decimal)):
        try:
            number = float(value)
        except OverflowError:
            return Value(kind=ValueKind.ERROR, error_code=ErrorCode.NUM)
        if not math.isfinite(number):
            return Value(kind=ValueKind.ERROR, error_code=ErrorCode.NUM)
        return Value(kind=ValueKind.NUMBER, number=number)
    converted = _value_of_input(value, date1904=date1904, path=path)
    if converted.kind == ValueKind.ARRAY:
        raise TypeError(_argument_message(path, "must be a cell value"))
    if converted.kind == ValueKind.NUMBER and not math.isfinite(converted.number):
        return Value(kind=ValueKind.ERROR, error_code=ErrorCode.NUM)
    return converted


def _write_callback_result(
    result: object,
    *,
    date1904: bool,
    label: str,
    path: str,
    scalar: Callable[[int], int],
    array: Callable[[int, int, int], int],
) -> int:
    """Convert and validate ``result`` completely, then hand it to ``scalar`` or ``array``.

    ``label`` opens every refusal of the grid shape: a ragged grid raises ``TypeError``, one past the Excel grid
    ``InvalidArgumentError``, and one past the engine element limit ``SecurityError``. An element refusal names
    ``path`` (``path[r][c]`` in a grid) after the public call, if any.
    """
    if not isinstance(result, list):
        with _ArgScope() as scope:
            value = _callback_scalar_value(result, date1904=date1904, path=path)
            out = scope.alloc(fm_value_t_size)
            _write_value_input(value, out, scope, path=path)
            return scalar(out)

    rows = len(result)
    columns = 0 if rows == 0 else len(result[0]) if isinstance(result[0], list) else -1
    for row in result:
        if not isinstance(row, list) or len(row) != columns:
            raise TypeError(f"{label} must be a rectangular array")
    if rows > _MAX_ROWS or columns > _MAX_COLUMNS:
        raise FormulonError(StatusCode.INVALID_ARGUMENT, f"{label} exceeds the grid", "")
    count = rows * columns
    if count > _MAX_RESULT_ELEMENTS:
        raise FormulonError(StatusCode.SECURITY_RESOURCE_LIMIT, f"{label} exceeds the array result limit", "")

    with _ArgScope() as scope:
        values_ptr = scope.value_array(count)
        index = 0
        for r, row in enumerate(result):
            for c, item in enumerate(row):
                element = f"{path}[{r}][{c}]"
                value = _callback_scalar_value(item, date1904=date1904, path=element)
                _write_value_input(value, values_ptr + index * fm_value_t_size, scope, path=element)
                index += 1
        return array(rows, columns, values_ptr)


def _set_callback_result(call: int, result: object, *, date1904: bool) -> None:
    _check(
        _write_callback_result(
            result,
            date1904=date1904,
            label=_CALLBACK_RESULT_LABEL,
            path=_CALLBACK_RESULT_LABEL,
            scalar=lambda ptr: LIB.fm_host_call_set_result_value(call, ptr),
            array=lambda rows, cols, ptr: LIB.fm_host_call_set_result_array(
                call, _uint(rows, "rows"), _uint(cols, "columns"), ptr
            ),
        )
    )


def _exception_message(exc: BaseException, *, fallback: str) -> str:
    try:
        # The bare message, as the JS bridge passes `e.message`; str() of a FormulonError adds the status.
        message = exc.message if isinstance(exc, FormulonError) else str(exc)
        if not isinstance(message, str):
            message = fallback
    except BaseException:
        message = fallback
    message = message or fallback
    return message.encode("utf-8", "replace").decode("utf-8").replace("\x00", "\\0")


def _fail_call(call: int, exc: BaseException) -> int:
    try:
        with _ArgScope() as scope:
            message = scope.cstr(_exception_message(exc, fallback=type(exc).__name__), path="message")
            LIB.fm_host_call_set_error_message(call, message)
    except BaseException:
        pass
    return int(StatusCode.BINDING_CALLBACK_EXCEPTION)


def _report_callback_failure(call: int, exc: BaseException) -> int:
    if isinstance(exc, (KeyboardInterrupt, SystemExit)):
        # An interrupt is re-raised after the export rather than logged as a failure.
        LIB._remember_host_interrupt(exc)
        return _fail_call(call, exc)
    _log_callback_error("host function callback failed", exc)
    return _fail_call(call, exc)


def _log_callback_error(message: str, exc: BaseException) -> None:
    try:
        logging.getLogger("formulon").exception(message, exc_info=(type(exc), exc, exc.__traceback__))
    except BaseException:
        pass


@dataclass
class _HostRegistration:
    handle: int
    mode: HostFunctionMode
    callback: HostFunctionCallback
    calls: dict[int, HostCall] = field(default_factory=dict)


class _HostRegistry:
    """Per-workbook callback owner and C registration adapter."""

    def __init__(self, *, date1904: bool) -> None:
        self.date1904 = date1904
        self.gc_only = False
        self._records: Dict[int, _HostRegistration] = {}
        self._pending_release: List[_HostRegistration] = []
        self._progress: Dict[int, IterativeProgressCallback] = {}

    def add(self, handle: int, input: Union[HostFunctionInput, HostFunction], callback: HostFunctionCallback) -> str:
        """Register ``callback`` with the C ABI and return the registered spelling."""
        if not callable(callback):
            raise TypeError(_argument_message("callback", "must be callable"))
        name, description, params, repeating_count, recalc_always, mode = _validate_registration(input)
        record_id = next(_record_ids)
        if record_id > _U32_MAX:
            raise FormulonError(StatusCode.SECURITY_RESOURCE_LIMIT, _argument_message("callback", "limit reached"))

        committed = False
        try:
            self._records[record_id] = _HostRegistration(handle, mode, callback)
            _registries_by_id[record_id] = self
            with _ArgScope() as scope:
                param_ptr = scope.struct_array(S.HOST_PARAM, len(params))
                for index, (param_name, param_description, kind, optional) in enumerate(params):
                    S.HOST_PARAM.pack(
                        LIB,
                        param_ptr + index * S.HOST_PARAM.size,
                        {
                            "name": scope.cstr(param_name, path=f"input.params[{index}].name"),
                            "description": scope.opt_cstr(param_description, path=f"input.params[{index}].description"),
                            "kind": _sint(kind, "kind"),
                            "optional": 1 if optional else 0,
                        },
                    )
                spec = scope.struct(S.HOST_FUNCTION_SPEC)
                S.HOST_FUNCTION_SPEC.pack(
                    LIB,
                    spec,
                    {
                        "name": scope.cstr(name, path="input.name"),
                        "description": scope.opt_cstr(description, path="input.description"),
                        "params": param_ptr,
                        "params_count": _uint(len(params), "params_count"),
                        "repeating_count": _uint(repeating_count, "repeating_count"),
                        "recalc_always": _tristate_default(recalc_always, "input.recalc_always"),
                        "thread_safe": 1,  # fm_tristate_t FALSE
                        "callback": LIB.formulon_host_trampoline(_HOST_IMPORT_CALL),
                        "user_data": record_id,
                        "free_user_data": LIB.formulon_host_trampoline(_HOST_IMPORT_RELEASE),
                        "mode": _sint(mode, "mode"),
                        "on_cancel": (
                            0 if mode == HostFunctionMode.SYNC else LIB.formulon_host_trampoline(_HOST_IMPORT_CANCEL)
                        ),
                    },
                )
                out_name = scope.out_ptr()
                try:
                    status = LIB.fm_workbook_add_host_function(handle, spec, out_name)
                finally:
                    committed = bool(LIB.read_u32(out_name))
                _check(status)
                return LIB.read_cstr(LIB.read_u32(out_name))
        except BaseException:
            if not committed:
                self._records.pop(record_id, None)
                _registries_by_id.pop(record_id, None)
            raise

    def reattach(self) -> None:
        """Map this registry's records again after a collection cleared the weak map before the finalizer ran."""
        for record_id in itertools.chain(self._records, self._progress):
            _registries_by_id[record_id] = self

    def set_progress(self, handle: int, callback: Optional[IterativeProgressCallback]) -> None:
        """Install ``callback`` as the workbook's iterative progress callback, or clear it with ``None``."""
        previous = list(self._progress)
        if callback is None:
            _check(LIB.fm_workbook_set_iterative_progress(handle, 0, 0))
        else:
            trampoline = LIB.formulon_host_trampoline(_HOST_IMPORT_PROGRESS)
            if trampoline == 0:
                raise FormulonError(StatusCode.INTERNAL_ERROR, _call_message("the engine has no progress trampoline"))
            record_id = next(_record_ids)
            if record_id > _U32_MAX:
                raise FormulonError(StatusCode.SECURITY_RESOURCE_LIMIT, _argument_message("callback", "limit reached"))
            self._progress[record_id] = callback
            _registries_by_id[record_id] = self
            try:
                _check(LIB.fm_workbook_set_iterative_progress(handle, trampoline, record_id))
            except BaseException:
                del self._progress[record_id]
                _registries_by_id.pop(record_id, None)
                raise
        # The engine no longer holds the previous record id.
        for record_id in previous:
            del self._progress[record_id]
            _registries_by_id.pop(record_id, None)

    def _run_progress(self, record_id: int, iteration: int, max_residual: float, max_iterations: int) -> int:
        callback = self._progress.get(record_id)
        if callback is None:
            return 1
        # A failure saved earlier in the same export stops the solve without running user code.
        if LIB._pending_host_interrupt() is not None:
            return 0
        try:
            result = callback(iteration, max_residual, max_iterations)
            return 1 if result is None or result else 0
        except BaseException as exc:
            LIB._remember_host_interrupt(exc)
            return 0

    def _release(self, record_id: int) -> None:
        record = self._records.pop(record_id, None)
        _registries_by_id.pop(record_id, None)
        if record is not None:
            record.handle = 0
            self._pending_release.append(record)

    def _cancel(self, record_id: int, token: int) -> None:
        record = self._records.get(record_id)
        if record is not None:
            host_call = record.calls.pop(token, None)
            if host_call is not None:
                host_call._cancel(gc_only=self.gc_only)

    def release_pending(self) -> None:
        """Drop callbacks detached by engine release imports outside the callback stack."""
        pending, self._pending_release = self._pending_release, []
        del pending

    def _invoke(self, record_id: int, call: int) -> int:
        record = self._records.get(record_id)
        if record is None:
            return int(StatusCode.BINDING_INVALID_HANDLE)
        # A pending interrupt fails later calls of the same export without running user code.
        interrupt = LIB._pending_host_interrupt()
        if interrupt is not None:
            return _fail_call(call, interrupt)
        host_call = None
        try:
            with _ArgScope() as scope:
                arg_count = _read_count(LIB.fm_host_call_get_arg_count, call)
                value_ptr = scope.alloc(fm_value_t_size)
                args = [_read_argument(call, index, value_ptr) for index in range(arg_count)]
            host_call = HostCall(caller=_read_caller(call))
            host_call._record = weakref.ref(record)
            host_call._mode = record.mode
            host_call._date1904 = self.date1904
            if record.mode == HostFunctionMode.STREAM:
                host_call._start(call, record)
            result = record.callback(host_call, *args)
            if record.mode == HostFunctionMode.STREAM:
                if result is not None:
                    if inspect.iscoroutine(result):
                        result.close()
                    raise TypeError(f"{_CALLBACK_RESULT_LABEL} must be None in STREAM mode")
                return int(StatusCode.OK)
            if record.mode == HostFunctionMode.ASYNC and inspect.iscoroutine(result):
                result.close()
                raise TypeError(
                    f"{_CALLBACK_RESULT_LABEL} must not be a coroutine in ASYNC mode; wrap it with asyncio.ensure_future"
                )
            add_done_callback = getattr(result, "add_done_callback", None)
            if record.mode == HostFunctionMode.ASYNC and callable(add_done_callback):
                host_call._start(call, record)
                host_call._future = result
                call_ref = weakref.ref(host_call)

                def done(future: _HostFuture) -> None:
                    active = call_ref()
                    if active is not None:
                        active._settle(future)

                add_done_callback(done)
                return int(StatusCode.OK)
            if record.mode == HostFunctionMode.SYNC and (callable(add_done_callback) or inspect.isawaitable(result)):
                if inspect.iscoroutine(result):
                    result.close()
                raise TypeError(f"{_CALLBACK_RESULT_LABEL} must not be awaitable in SYNC mode")
            host_call._close_cancel()
            _set_callback_result(call, result, date1904=host_call._date1904)
            return int(StatusCode.OK)
        except BaseException as exc:
            if host_call is not None and host_call._token == 0:
                host_call._close_cancel()
            return _report_callback_failure(call, exc)


def _dispatch_progress_import(iteration: int, max_residual: float, max_iterations: int, record_id: int) -> int:
    """Run the iterative progress callback ``record_id`` names; 0 stops the solve."""
    registry = _registries_by_id.get(record_id & _U32_MAX)
    if registry is None:
        return 1
    return registry._run_progress(record_id & _U32_MAX, iteration, max_residual, max_iterations)


def _dispatch_host_import(kind: int, record_id: int, token: int, call: int) -> int:
    """Dispatch a C host import; never let a Python exception cross Wasmtime."""
    try:
        record_id &= _U32_MAX
        registry = _registries_by_id.get(record_id)
        if registry is None:
            return int(StatusCode.BINDING_INVALID_HANDLE)
        if kind == _HOST_IMPORT_CALL:
            return registry._invoke(record_id, call)
        if kind == _HOST_IMPORT_RELEASE:
            registry._release(record_id)
            return int(StatusCode.OK)
        if kind == _HOST_IMPORT_CANCEL:
            registry._cancel(record_id, token)
            return int(StatusCode.OK)
        return int(StatusCode.INVALID_ARGUMENT)
    except BaseException as exc:
        if kind == _HOST_IMPORT_CALL and call:
            return _report_callback_failure(call, exc)
        return int(StatusCode.INTERNAL_ERROR)
