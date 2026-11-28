"""Synchronous host-function records, registration and callback marshalling."""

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
from typing import Callable, Dict, List, Literal, Optional, Sequence, Union

from . import _structs as S
from ._c import LIB, FormulonError, ValueKind, _sint, _uint, fm_value_t_size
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
    _require_bool,
    _tristate_default,
    _write_value_input,
    to_native,
)

__all__ = [
    "HostParamKind",
    "HostParam",
    "HostParamInput",
    "HostFunction",
    "HostFunctionInput",
    "HostCaller",
    "HostArea",
    "HostReference",
    "HostCall",
    "HostFunctionCallback",
    "Omitted",
    "OMITTED",
]


class HostParamKind(IntEnum):
    """How a declared host-function parameter receives its formula argument."""

    VALUE = 0
    ARRAY = 1
    REFERENCE = 2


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
    """A parameter declaration supplied when registering a host function."""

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


@dataclass
class HostFunctionInput:
    """Metadata supplied to :meth:`Workbook.add_host_function`."""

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


@dataclass(frozen=True)
class HostCall:
    """The context supplied as the first argument to a host callback."""

    #: The stored formula caller, or ``None`` for non-cell evaluation contexts.
    caller: Optional[HostCaller]


class _OmittedType(Enum):
    """Enum type backing the singleton :data:`OMITTED` sentinel."""

    OMITTED = "OMITTED"

    def __repr__(self) -> str:
        return "formulon.OMITTED"


#: Sentinel passed for an omitted formula argument.
OMITTED: Literal[_OmittedType.OMITTED] = _OmittedType.OMITTED
#: Annotation type of :data:`OMITTED`.
Omitted = Literal[_OmittedType.OMITTED]

#: A host callback: receives a :class:`HostCall`, then one argument per declared parameter (:data:`OMITTED` when
#: omitted, ``None`` when blank) and any repeating arguments, and returns a scalar or a list of equal-length row
#: lists. A ``None`` result, whole or as an element, reads as ``0``; a raised exception gives ``#VALUE!`` and a
#: ``formulon`` log entry; workbook methods called from it raise ``StatusCode.GRAPH_RECALC_REENTRANT``.
HostFunctionCallback = Callable[..., Union[CellValueInput, List[List[CellValueInput]]]]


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
# Import kinds; mirror kHostImportCall / kHostImportRelease in src/c_api/parts/host_import_trampoline.cpp.
_HOST_IMPORT_CALL = 0
_HOST_IMPORT_RELEASE = 1

# Workbook methods and import dispatch already hold LIB.call_lock. The
# dispatch table must not keep a callback that captures its Workbook alive.
_record_ids = itertools.count(1)
_registries_by_id: weakref.WeakValueDictionary[int, _HostRegistry] = weakref.WeakValueDictionary()


def _invalid_argument(path: str, constraint: str, value: object) -> FormulonError:
    return FormulonError(StatusCode.INVALID_ARGUMENT, _argument_message(path, constraint), f"{path}={value!r}")


def _host_text(value: object, field_name: str) -> str:
    if not isinstance(value, str):
        raise TypeError(_argument_message(field_name, f"must be a str, got {type(value).__name__}"))
    return value


def _optional_text(value: object, field_name: str) -> Optional[str]:
    if value is None:
        return None
    return _host_text(value, field_name)


def _strict_bool_or_none(value: object, field_name: str) -> Optional[bool]:
    if value is None:
        return None
    return _require_bool(value, field_name)


def _enum_input(value: object, field_name: str) -> int:
    if isinstance(value, bool) or not isinstance(value, int):
        raise TypeError(_argument_message(field_name, f"must be a HostParamKind, got {type(value).__name__}"))
    try:
        return int(HostParamKind(value))
    except ValueError:
        raise _invalid_argument(field_name, "is not a HostParamKind", value) from None


def _validate_registration(
    input: object,
) -> tuple[str, Optional[str], list[tuple[str, Optional[str], int, bool]], int, Optional[bool]]:
    if not isinstance(input, (HostFunctionInput, HostFunction)):
        raise TypeError(
            _argument_message("input", f"must be a HostFunctionInput or HostFunction, got {type(input).__name__}")
        )

    name = _host_text(input.name, "input.name")
    description = _optional_text(input.description, "input.description")
    if isinstance(input.params, (str, bytes)) or not isinstance(input.params, Sequence):
        raise TypeError(_argument_message("input.params", "must be a sequence"))
    if len(input.params) > _MAX_PARAMS:
        raise _invalid_argument("input.params", "must contain at most 255 parameters", len(input.params))

    params: list[tuple[str, Optional[str], int, bool]] = []
    for index, param in enumerate(input.params):
        path = f"input.params[{index}]"
        if not isinstance(param, (HostParamInput, HostParam)):
            raise TypeError(
                _argument_message(path, f"must be a HostParamInput or HostParam, got {type(param).__name__}")
            )
        param_name = _host_text(param.name, f"{path}.name")
        param_description = _optional_text(param.description, f"{path}.description")
        kind = _enum_input(param.kind, f"{path}.kind")
        optional = _strict_bool_or_none(param.optional, f"{path}.optional")
        params.append((param_name, param_description, kind, bool(optional)))

    repeating_count = _uint(input.repeating_count, "input.repeating_count", bits=64)
    if repeating_count > _U32_MAX:
        raise _invalid_argument("input.repeating_count", "exceeds the number of parameters", repeating_count)
    recalc_always = _strict_bool_or_none(input.recalc_always, "input.recalc_always")
    return name, description, params, repeating_count, recalc_always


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
                kind=HostParamKind(param["kind"]),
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
    )


def _read_u32(fn, call: int, *indices: int) -> int:
    with _ArgScope() as scope:
        out = scope.out_ptr()
        _check(fn(call, *indices, out))
        return LIB.read_u32(out)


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


def _read_area(call: int, arg_index: int, area_index: int) -> HostArea:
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
        values: List[List[NativeValue]] = []
        value_index = 0
        value_ptr = scope.alloc(fm_value_t_size)
        for _row in range(info["rows"]):
            row: List[NativeValue] = []
            for _column in range(info["columns"]):
                _check(
                    LIB.fm_host_call_get_arg_area_value_at(
                        call,
                        _uint(arg_index, "arg_index", bits=64, role="position"),
                        _uint(area_index, "area_index", bits=64, role="position"),
                        _uint(value_index, "value_index", bits=64, role="position"),
                        value_ptr,
                    )
                )
                row.append(to_native(Value._from_wasm(value_ptr)))
                value_index += 1
            values.append(row)
    return HostArea(range=host_range, sheet_name=LIB.read_cstr(info["sheet_name"]), values=values)


def _read_argument(call: int, arg_index: int, value_ptr: int) -> Union[NativeValue, HostReference, Omitted]:
    with _ArgScope() as scope:
        kind_out = scope.out_ptr()
        _check(LIB.fm_host_call_get_arg_kind(call, _uint(arg_index, "arg_index", bits=64, role="position"), kind_out))
        kind = LIB.read_i32(kind_out)

    if kind == _ARG_OMITTED:
        return OMITTED
    if kind == _ARG_REFERENCE:
        area_count = _read_u32(LIB.fm_host_call_get_arg_area_count, call, arg_index)
        return HostReference(areas=[_read_area(call, arg_index, area_index) for area_index in range(area_count)])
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
        value_count = _read_u32(LIB.fm_host_call_get_arg_value_count, call, arg_index)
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
        values: List[List[NativeValue]] = []
        value_index = 0
        for _row in range(rows):
            row: List[NativeValue] = []
            for _column in range(columns):
                _check(
                    LIB.fm_host_call_get_arg_value_at(
                        call,
                        _uint(arg_index, "arg_index", bits=64, role="position"),
                        _uint(value_index, "value_index", bits=64, role="position"),
                        value_ptr,
                    )
                )
                row.append(to_native(Value._from_wasm(value_ptr)))
                value_index += 1
            values.append(row)
        return values


def _callback_scalar_value(value: object, *, date1904: bool) -> Value:
    if isinstance(value, bool):
        return _value_of_input(value, date1904=date1904)
    if isinstance(value, (numbers.Real, decimal.Decimal)):
        try:
            number = float(value)
        except OverflowError:
            return Value(kind=ValueKind.ERROR, error_code=ErrorCode.NUM)
        if not math.isfinite(number):
            return Value(kind=ValueKind.ERROR, error_code=ErrorCode.NUM)
        return Value(kind=ValueKind.NUMBER, number=number)
    converted = _value_of_input(value, date1904=date1904)
    if converted.kind == ValueKind.ARRAY:
        raise TypeError("a scalar callback result cannot be an array Value")
    if converted.kind == ValueKind.NUMBER and not math.isfinite(converted.number):
        return Value(kind=ValueKind.ERROR, error_code=ErrorCode.NUM)
    return converted


def _set_callback_result(call: int, result: object, *, date1904: bool) -> None:
    if not isinstance(result, list):
        with _ArgScope() as scope:
            value = _callback_scalar_value(result, date1904=date1904)
            out = scope.alloc(fm_value_t_size)
            _write_value_input(value, out, scope)
            _check(LIB.fm_host_call_set_result_value(call, out))
            return

    rows = len(result)
    if rows > _MAX_ROWS:
        raise ValueError("callback result exceeds the Excel row limit")
    if rows == 0:
        columns = 0
    else:
        first = result[0]
        if not isinstance(first, list):
            raise TypeError("array callback results must be lists of rows")
        columns = len(first)
        for row_index, row in enumerate(result):
            if not isinstance(row, list):
                raise TypeError(f"array callback result row {row_index} must be a list")
            if len(row) != columns:
                raise ValueError("array callback result must be rectangular")
    if columns > _MAX_COLUMNS:
        raise ValueError("callback result exceeds the Excel column limit")
    count = rows * columns
    if count > _MAX_RESULT_ELEMENTS:
        raise ValueError("callback result exceeds the engine element limit")

    with _ArgScope() as scope:
        values_ptr = scope.value_array(count)
        index = 0
        for row in result:
            for item in row:
                value = _callback_scalar_value(item, date1904=date1904)
                _write_value_input(value, values_ptr + index * fm_value_t_size, scope)
                index += 1
        _check(LIB.fm_host_call_set_result_array(call, _uint(rows, "rows"), _uint(columns, "columns"), values_ptr))


def _exception_message(exc: BaseException) -> str:
    try:
        message = str(exc)
    except BaseException:
        message = type(exc).__name__
    if not message:
        message = type(exc).__name__
    return message.encode("utf-8", "replace").decode("utf-8").replace("\x00", "\\0")


def _fail_call(call: int, exc: BaseException) -> int:
    try:
        with _ArgScope() as scope:
            message = scope.cstr(_exception_message(exc))
            LIB.fm_host_call_set_error_message(call, message)
    except BaseException:
        pass
    return int(StatusCode.BINDING_CALLBACK_EXCEPTION)


def _report_callback_failure(call: int, exc: BaseException) -> int:
    if isinstance(exc, (KeyboardInterrupt, SystemExit)):
        # An interrupt is re-raised after the export rather than logged as a failure.
        LIB._remember_host_interrupt(exc)
        return _fail_call(call, exc)
    try:
        logging.getLogger("formulon").exception(
            "host function callback failed", exc_info=(type(exc), exc, exc.__traceback__)
        )
    except BaseException:
        pass
    return _fail_call(call, exc)


class _HostRegistry:
    """Per-workbook callback owner and C registration adapter."""

    def __init__(self, *, date1904: bool) -> None:
        self.date1904 = date1904
        self._records: Dict[int, HostFunctionCallback] = {}
        self._pending_release: List[HostFunctionCallback] = []

    def add(self, handle: int, input: Union[HostFunctionInput, HostFunction], callback: HostFunctionCallback) -> str:
        """Register ``callback`` with the C ABI and return the registered spelling."""
        if not callable(callback):
            raise TypeError(_argument_message("callback", f"must be callable, got {type(callback).__name__}"))
        name, description, params, repeating_count, recalc_always = _validate_registration(input)
        record_id = next(_record_ids)
        if record_id > _U32_MAX:
            raise FormulonError(StatusCode.SECURITY_RESOURCE_LIMIT, _argument_message("callback", "limit reached"))

        committed = False
        try:
            self._records[record_id] = callback
            _registries_by_id[record_id] = self
            with _ArgScope() as scope:
                param_ptr = scope.struct_array(S.HOST_PARAM, len(params))
                for index, (param_name, param_description, kind, optional) in enumerate(params):
                    S.HOST_PARAM.pack(
                        LIB,
                        param_ptr + index * S.HOST_PARAM.size,
                        {
                            "name": scope.cstr(param_name),
                            "description": scope.opt_cstr(param_description),
                            "kind": _sint(kind, "kind"),
                            "optional": 1 if optional else 0,
                        },
                    )
                spec = scope.struct(S.HOST_FUNCTION_SPEC)
                S.HOST_FUNCTION_SPEC.pack(
                    LIB,
                    spec,
                    {
                        "name": scope.cstr(name),
                        "description": scope.opt_cstr(description),
                        "params": param_ptr,
                        "params_count": _uint(len(params), "params_count"),
                        "repeating_count": _uint(repeating_count, "repeating_count"),
                        "recalc_always": _tristate_default(recalc_always),
                        "thread_safe": 0,
                        "callback": LIB.formulon_host_trampoline(_HOST_IMPORT_CALL),
                        "user_data": record_id,
                        "free_user_data": LIB.formulon_host_trampoline(_HOST_IMPORT_RELEASE),
                    },
                )
                out_name = scope.out_ptr()
                _check(LIB.fm_workbook_add_host_function(handle, spec, out_name))
                committed = True
                return LIB.read_cstr(LIB.read_u32(out_name))
        except BaseException:
            if not committed:
                self._records.pop(record_id, None)
                _registries_by_id.pop(record_id, None)
            raise

    def reattach(self) -> None:
        """Map this registry's records again after a collection cleared the weak map before the finalizer ran."""
        for record_id in self._records:
            _registries_by_id[record_id] = self

    def _release(self, record_id: int) -> None:
        record = self._records.pop(record_id, None)
        _registries_by_id.pop(record_id, None)
        if record is not None:
            self._pending_release.append(record)

    def release_pending(self) -> None:
        """Drop callbacks detached by engine release imports outside the callback stack."""
        pending, self._pending_release = self._pending_release, []
        del pending

    def _invoke(self, record_id: int, call: int) -> int:
        callback = self._records.get(record_id)
        if callback is None:
            return int(StatusCode.BINDING_INVALID_HANDLE)
        # A pending interrupt fails later calls of the same export without running user code.
        interrupt = LIB._pending_host_interrupt()
        if interrupt is not None:
            return _fail_call(call, interrupt)
        try:
            with _ArgScope() as scope:
                arg_count = _read_u32(LIB.fm_host_call_get_arg_count, call)
                value_ptr = scope.alloc(fm_value_t_size)
                args = [_read_argument(call, index, value_ptr) for index in range(arg_count)]
            host_call = HostCall(caller=_read_caller(call))
            result = callback(host_call, *args)
            if inspect.isawaitable(result):
                if inspect.iscoroutine(result):
                    result.close()
                raise TypeError("a synchronous host function returned an awaitable")
            _set_callback_result(call, result, date1904=self.date1904)
            return int(StatusCode.OK)
        except BaseException as exc:
            return _report_callback_failure(call, exc)


def _dispatch_host_import(kind: int, record_id: int, token: int, call: int) -> int:
    """Dispatch a C callback/release import; never let a Python exception cross Wasmtime."""
    del token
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
        return int(StatusCode.INVALID_ARGUMENT)
    except BaseException as exc:
        if kind == _HOST_IMPORT_CALL and call:
            return _report_callback_failure(call, exc)
        return int(StatusCode.INTERNAL_ERROR)
