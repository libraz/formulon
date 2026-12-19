"""Synchronous host function registration and formula evaluation through the Python binding."""

from __future__ import annotations

import asyncio
import builtins
import concurrent.futures
import datetime
import gc
import json
import math
import threading
import unittest
import warnings
from pathlib import Path
from unittest import mock

import formulon
from formulon import (
    OMITTED,
    CalcMode,
    CellAddress,
    CellRect,
    DataTableInput,
    DataValidationInput,
    DefinedNameInput,
    ErrorCode,
    ExcelError,
    FormulonError,
    HostArea,
    HostCaller,
    HostFunction,
    HostFunctionInput,
    HostFunctionMode,
    HostParam,
    HostParamInput,
    HostParamKind,
    HostReference,
    SheetRect,
    StatusCode,
    ValidationType,
    Workbook,
    _host_functions,
)

REPO_ROOT = Path(__file__).resolve().parents[3]
API_DIR = REPO_ROOT / "tools" / "api"


def _case_table(name: str) -> dict:
    return json.loads((API_DIR / name).read_text(encoding="utf-8"))


def _expected_native(value):
    if isinstance(value, list):
        return [_expected_native(item) for item in value]
    if isinstance(value, dict):
        if "error" in value:
            return ExcelError(ErrorCode[value["error"].upper()])
        if "omitted" in value:
            return OMITTED
        return HostReference(
            areas=[
                HostArea(
                    range=SheetRect(area["range"]["sheet"], CellRect(**area["range"]["rect"])),
                    sheet_name=area["sheet_name"],
                    values=_expected_native(area["values"]),
                )
                for area in value["areas"]
            ]
        )
    return float(value) if isinstance(value, int) and not isinstance(value, bool) else value


def _expected_caller(value):
    if value is None:
        return None
    return HostCaller(sheet_index=value["sheet_index"], cell=CellAddress(**value["cell"]))


def _binding_text(code_units):
    units = b"".join(unit.to_bytes(2, "little") for unit in code_units)
    return units.decode("utf-16-le", errors="surrogatepass")


def _callback_result(value):
    if isinstance(value, dict):
        if "utf16" in value:
            return _binding_text(value["utf16"])
        if "text_repeat" in value:
            text, count = value["text_repeat"]
            return text * count
        if "array_shape" in value:
            shape = value["array_shape"]
            return [[1] * shape["cols"]] * shape["rows"]
    # Keep Python integers intact until the binding converts the callback result.
    if isinstance(value, list):
        return [_callback_result(item) for item in value]
    return _expected_native(value) if isinstance(value, dict) else value


def _unreachable_workbook_cycle() -> list:
    """Leave a Workbook reachable only through its own host callback and return its record ids."""
    doomed = Workbook.create_default()
    doomed.add_host_function(HostFunctionInput(name="DOOMED"), lambda _call: doomed)
    return list(doomed._host_registry._records)


def _registration_input(fields):
    registration = dict(fields)
    registration.pop("on_cancel", None)
    if isinstance(registration.get("params"), list):
        registration["params"] = [HostParamInput(**param) for param in registration["params"]]
    mode = registration.get("mode")
    if type(mode) is int and mode in HostFunctionMode._value2member_map_:
        registration["mode"] = HostFunctionMode(mode)
    return HostFunctionInput(**registration)


def _registration_operation(ws, wb, spec):
    action = spec.get("operation", "add")
    fields = {
        key: value
        for key, value in spec.items()
        if key
        not in {
            "before",
            "operation",
            "callback",
            "during_callback",
            "only",
            "expected_name",
            "expected_mode",
            "params_count",
        }
    }
    registration = {"name": "HOSTTEST", **fields}
    if "params_count" in spec:
        registration["params"] = [{"name": f"arg{index + 1}"} for index in range(spec["params_count"])]
    if isinstance(fields.get("name"), dict):
        registration["name"] = _binding_text(fields["name"]["utf16"])
    if fields.get("repeating_count") in ("NaN", "Infinity"):
        registration["repeating_count"] = float(fields["repeating_count"])

    if action == "add":
        registration_input = _registration_input(registration)
        callback = spec.get("callback", lambda _call: 7)
        return lambda: wb.add_host_function(registration_input, callback)
    if action == "remove":
        return lambda: wb.remove_host_function(registration["name"])
    if action == "clear":
        return wb.clear_host_functions
    if action == "get":

        def get_name():
            return wb.get_host_function(registration["name"])

        return get_name
    if action == "set_value":
        return lambda: ws.set_value("A1", 9)
    if action == "destroy":
        return wb.close
    raise AssertionError(f"unknown registration operation: {action}")


class HostFunctionTests(unittest.TestCase):
    def _assert_native(self, actual, expected) -> None:
        self.assertIs(type(actual), type(expected))
        if isinstance(expected, list):
            self.assertEqual(len(actual), len(expected))
            for value, want in zip(actual, expected):
                self._assert_native(value, want)
        elif isinstance(expected, HostReference):
            self.assertEqual(actual, expected)
            self.assertIs(type(actual.areas), list)
            for area, want in zip(actual.areas, expected.areas):
                self.assertIs(type(area), HostArea)
                self._assert_native(area.values, want.values)
        elif expected is OMITTED:
            self.assertIs(actual, OMITTED)
        else:
            self.assertEqual(actual, expected)
            if isinstance(expected, float) and expected == 0:
                self.assertEqual(math.copysign(1.0, actual), math.copysign(1.0, expected))

    def _assert_failure(self, operation, name: str) -> None:
        if name in StatusCode.__members__:
            with self.assertRaises(FormulonError) as caught:
                operation()
            self.assertEqual(caught.exception.code, StatusCode[name])
        else:
            error_class = getattr(builtins, name, None) or getattr(formulon, name)
            with self.assertRaises(error_class) as caught:
                operation()
            self.assertIs(type(caught.exception), error_class)

    def _evaluate(self, ws, wb, row, invocations):
        context = row["context"]
        formula = row["formula"]
        if context == "cell":
            ws.set_formula("D5", formula)
            want = row["expected"]
            if not isinstance(want, list):
                return ws.get_value("D5")
            if len(want) == 1 and len(want[0]) == 1:
                return [[ws.get_value("D5")]]
            spill = ws.get_spill("D5")
            self.assertIsNotNone(spill, "the cell has a committed spill")
            self.assertFalse(spill.blocked)
            self.assertEqual(spill.range, CellRect(4, 3, 3 + len(want), 2 + len(want[0])))
            return ws.get_values(spill.range)
        if context == "adhoc":
            return ws.evaluate_formula("D5", formula)
        if context == "cf":
            return ws.evaluate_cf_formula("D5", "D5", formula)
        if context == "dv":
            ws.add_validation(
                DataValidationInput(type=ValidationType.CUSTOM, ranges="D5", formula1=formula, allow_blank=False)
            )
            return ws.validate_value("D5", 1).valid
        if context == "data_table":
            wb.set_calc_mode(CalcMode.AUTO_NO_TABLE)
            expr = formula[1:]
            ws.set_formula("D5", f"=IF(ISBLANK($Z$1),{expr},{expr})")
            ws.set_value("C6", 1)
            ws.add_data_table(DataTableInput(range="D6:D6", column_input="Z1"))
            wb.recalc()
            invocations.clear()
            wb.recalc_data_tables()
            return ws.get_value("D6")
        self.fail(f"unknown evaluation context: {context}")

    def test_callback_can_read_caller_but_workbook_methods_reject_reentry(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb[0]
            callers = []
            errors = []

            def callback(call):
                callers.append(call.caller)
                try:
                    wb.list_host_functions()
                except FormulonError as error:
                    errors.append(error)
                return 7

            wb.add_host_function(HostFunctionInput(name="HOSTTEST"), callback)
            ws.set_formula("D5", "=HOSTTEST()")
            self.assertEqual(ws.get_value("D5"), 7)
            self.assertEqual(callers, [HostCaller(sheet_index=0, cell=CellAddress(4, 3))])
            self.assertEqual([error.code for error in errors], [StatusCode.GRAPH_RECALC_REENTRANT])

    def test_callback_exception_gives_a_cell_error_and_the_workbook_remains_usable(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb[0]

            def callback(_call):
                raise RuntimeError("callback failed")

            wb.add_host_function(HostFunctionInput(name="HOSTTEST"), callback)
            ws.set_formula("D5", "=HOSTTEST()")
            self.assertEqual(ws.get_value("D5"), ExcelError(ErrorCode.VALUE))
            wb.remove_host_function("HOSTTEST")
            wb.add_host_function(HostFunctionInput(name="HOSTTEST"), lambda _call: 8)
            self.assertEqual(ws.get_value("D5"), 8)

    def test_callback_interrupts_are_reraised_after_the_cell_error_is_cached(self) -> None:
        for exception_type in (KeyboardInterrupt, SystemExit):
            with self.subTest(exception=exception_type), Workbook.create_default() as wb:
                ws = wb[0]
                calls = 0

                def callback(_call):
                    nonlocal calls
                    calls += 1
                    raise exception_type

                wb.add_host_function(HostFunctionInput(name="HOSTTEST"), callback)
                ws.set_formula("D5", "=HOSTTEST()")
                with self.assertRaises(exception_type):
                    ws.get_value("D5")
                self.assertEqual(ws.get_value("D5"), ExcelError(ErrorCode.VALUE))
                self.assertEqual(calls, 1)
                wb.remove_host_function("HOSTTEST")
                wb.add_host_function(HostFunctionInput(name="HOSTTEST"), lambda _call: 8)
                self.assertEqual(ws.get_value("D5"), 8)

    def test_pending_interrupt_skips_later_calls_of_the_same_recalc(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb[0]
            calls = 0

            def callback(_call, _value):
                nonlocal calls
                calls += 1
                raise KeyboardInterrupt

            wb.add_host_function(HostFunctionInput(name="HOSTTEST", params=[HostParamInput(name="value")]), callback)
            ws.set_formula("D5", "=HOSTTEST({1,2,3})")
            with self.assertRaises(KeyboardInterrupt):
                ws.get_value("D5")
            self.assertEqual(calls, 1)
            self.assertEqual(ws.get_value("D5"), ExcelError(ErrorCode.VALUE))

    def test_workbook_collected_during_a_callback_is_destroyed_after_the_export(self) -> None:
        in_callback = False
        released = []
        release = _host_functions._HostRegistry._release

        def recording_release(registry, record_id):
            released.append((record_id, in_callback))
            release(registry, record_id)

        gc_enabled = gc.isenabled()
        gc.disable()
        try:
            with mock.patch.object(_host_functions._HostRegistry, "_release", recording_release):
                with Workbook.create_default() as wb:
                    ws = wb[0]
                    doomed_ids = _unreachable_workbook_cycle()

                    def callback(_call):
                        nonlocal in_callback
                        in_callback = True
                        try:
                            gc.collect()
                        finally:
                            in_callback = False
                        return 7

                    wb.add_host_function(HostFunctionInput(name="HOSTTEST"), callback)
                    ws.set_formula("D5", "=HOSTTEST()")
                    self.assertEqual(ws.get_value("D5"), 7)
                    self.assertEqual(released, [(record_id, False) for record_id in doomed_ids])
        finally:
            if gc_enabled:
                gc.enable()

    def test_nonfinite_callback_results_become_numeric_errors(self) -> None:
        for value in (math.nan, math.inf, -math.inf):
            with self.subTest(value=value), Workbook.create_default() as wb:
                ws = wb[0]
                wb.add_host_function(HostFunctionInput(name="HOSTTEST"), lambda _call: value)
                ws.set_formula("D5", "=HOSTTEST()")
                self.assertEqual(ws.get_value("D5"), ExcelError(ErrorCode.NUM))

    def test_callback_integer_beyond_double_range_becomes_a_numeric_error(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb[0]
            wb.add_host_function(HostFunctionInput(name="HOSTTEST"), lambda _call: 10**400)
            ws.set_formula("D5", "=HOSTTEST()")
            self.assertEqual(ws.get_value("D5"), ExcelError(ErrorCode.NUM))

    def test_future_returned_by_a_sync_callback_gives_a_cell_error(self) -> None:
        future: concurrent.futures.Future[int] = concurrent.futures.Future()
        future.set_result(7)
        with Workbook.create_default() as wb:
            ws = wb[0]
            wb.add_host_function(HostFunctionInput(name="HOSTTEST"), lambda _call: future)
            ws.set_formula("D5", "=HOSTTEST()")
            self.assertEqual(ws.get_value("D5"), ExcelError(ErrorCode.VALUE))

    def test_coroutine_returned_by_a_sync_callback_gives_a_cell_error_without_a_warning(self) -> None:
        async def pending() -> int:
            return 7

        with Workbook.create_default() as wb:
            ws = wb[0]
            wb.add_host_function(HostFunctionInput(name="HOSTTEST"), lambda _call: pending())
            ws.set_formula("D5", "=HOSTTEST()")
            with warnings.catch_warnings():
                warnings.simplefilter("error", RuntimeWarning)
                self.assertEqual(ws.get_value("D5"), ExcelError(ErrorCode.VALUE))
                gc.collect()

    def test_unconvertible_callback_result_gives_a_cell_error(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb[0]
            wb.add_host_function(HostFunctionInput(name="HOSTTEST"), lambda _call: object())
            ws.set_formula("D5", "=HOSTTEST()")
            self.assertEqual(ws.get_value("D5"), ExcelError(ErrorCode.VALUE))

    def test_refused_callback_result_classes_and_bare_failure_text(self) -> None:
        row = [0] * 16384
        cases = [
            ([[1], [2, 3]], TypeError),
            ([[0] * 16385], formulon.InvalidArgumentError),
            ([row] * 1025, formulon.SecurityError),
        ]
        for result, expected in cases:
            with self.subTest(expected=expected.__name__), Workbook.create_default() as wb:
                ws = wb[0]
                lib = _host_functions.LIB
                original = lib.fm_host_call_set_error_message
                messages = []

                def record_message(call, message_ptr, original=original, lib=lib, messages=messages):
                    messages.append(lib.read_cstr(message_ptr))
                    return original(call, message_ptr)

                wb.add_host_function(HostFunctionInput(name="HOSTTEST"), lambda _call, result=result: result)
                ws.set_formula("D5", "=HOSTTEST()")
                with (
                    mock.patch.object(lib, "fm_host_call_set_error_message", side_effect=record_message),
                    self.assertLogs("formulon", level="ERROR") as captured,
                ):
                    value = ws.get_value("D5")
                self.assertEqual(value, ExcelError(ErrorCode.VALUE))
                self.assertTrue(any(record.exc_info and record.exc_info[0] is expected for record in captured.records))
                # The engine receives the bare message, as from the JS bridge, without the status prefix.
                self.assertEqual(len(messages), 1)
                self.assertFalse(messages[0].startswith("["))

    def test_registration_rejects_wrong_typed_fields_and_callbacks(self) -> None:
        with Workbook.create_default() as wb:
            registration = {"name": "HOSTTEST"}
            for fields in (
                {"name": 1},
                {"description": 1},
                {"params": "x"},
                {"params": {"name": "arg"}},
                {"repeating_count": "1"},
                {"recalc_always": 1},
                {"params": [{"name": "arg", "optional": 1}]},
                {"params": [{"name": "arg", "kind": "Value"}]},
            ):
                with self.subTest(fields=fields):
                    input_record = _registration_input({**registration, **fields})
                    with self.assertRaises(TypeError):
                        wb.add_host_function(input_record, lambda _call: 7)
            input_record = HostFunctionInput(name="HOSTTEST")
            with self.assertRaises(TypeError):
                wb.add_host_function(input_record)
            for callback in (None, 1):
                with self.subTest(callback=callback), self.assertRaises(TypeError):
                    wb.add_host_function(input_record, callback)
            self.assertEqual(wb.list_host_functions(), [])

    def test_function_metadata_can_be_registered_again_with_a_callback(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb[0]
            input_record = HostFunctionInput(
                name="HOSTTEST",
                description="Returns the first array element",
                params=[
                    HostParamInput(name="values", kind=HostParamKind.ARRAY, optional=False, description="Input values"),
                    HostParamInput(name="source", kind=HostParamKind.REFERENCE, optional=True),
                ],
                repeating_count=1,
                recalc_always=True,
            )
            expected = HostFunction(
                name="HOSTTEST",
                description="Returns the first array element",
                params=[
                    HostParam(name="values", kind=HostParamKind.ARRAY, optional=False, description="Input values"),
                    HostParam(name="source", kind=HostParamKind.REFERENCE, optional=True, description=None),
                ],
                repeating_count=1,
                min_arity=1,
                max_arity=255,
                recalc_always=True,
                mode=HostFunctionMode.SYNC,
            )
            self.assertEqual(wb.add_host_function(input_record, lambda _call, *_args: 7), "HOSTTEST")
            record = wb.get_host_function("HOSTTEST")
            self.assertEqual(record, expected)
            self.assertIs(record.recalc_always, True)
            self.assertEqual(wb.list_host_functions(), [expected])
            wb.clear_host_functions()
            self.assertIsNone(wb.get_host_function("HOSTTEST"))
            self.assertEqual(wb.add_host_function(record, lambda _call, values, _source: values[0][0]), "HOSTTEST")
            self.assertEqual(wb.get_host_function("HOSTTEST"), expected)
            ws.set_formula("D5", "=HOSTTEST(12)")
            self.assertEqual(ws.get_value("D5"), 12)

    def test_removing_and_readding_a_function_is_visible_on_the_next_auto_read(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb[0]
            wb.set_calc_mode(CalcMode.AUTO)
            wb.add_host_function(HostFunctionInput(name="HOSTTEST"), lambda _call: 7)
            ws.set_formula("D5", "=HOSTTEST()")
            self.assertEqual(ws.get_value("D5"), 7)
            wb.remove_host_function("HOSTTEST")
            self.assertEqual(ws.get_value("D5"), ExcelError(ErrorCode.NAME))
            wb.add_host_function(HostFunctionInput(name="HOSTTEST"), lambda _call: 8)
            self.assertEqual(ws.get_value("D5"), 8)

    def test_defined_name_shadows_a_host_function_only_in_its_scope(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb[0]
            other = wb.add_sheet("Other")
            wb.set_defined_name(DefinedNameInput(name="HOSTTEST", formula="=LAMBDA(19)", scope=ws))
            wb.add_host_function(HostFunctionInput(name="HOSTTEST"), lambda _call: 7)
            ws.set_formula("D5", "=HOSTTEST()")
            other.set_formula("D5", "=HOSTTEST()")
            self.assertEqual(ws.get_value("D5"), 19)
            self.assertEqual(other.get_value("D5"), 7)

    def test_shared_call_cases(self) -> None:
        rows = [
            row for row in _case_table("host_function_cases.json")["calls"] if "only" not in row or "py" in row["only"]
        ]
        self.assertTrue(rows)
        passed = 0
        for row in rows:
            with self.subTest(row["id"]), Workbook.create_default() as wb:
                ws = wb[0]
                wb.add_sheet("Sheet2")
                for cell, value in row["sheet"].items():
                    ws.set_value(cell, _expected_native(value))
                invocations = []
                result = _callback_result(row["result"])

                def callback(call, *args):
                    invocations.append((list(args), call.caller))
                    return result

                name = wb.add_host_function(
                    HostFunctionInput(
                        name="HOSTTEST",
                        params=[
                            HostParamInput(
                                name=f"arg{index + 1}",
                                kind=HostParamKind(param["kind"]),
                                optional=param["optional"],
                            )
                            for index, param in enumerate(row["params"])
                        ],
                        repeating_count=row["repeating_count"],
                        recalc_always=row["recalc_always"],
                    ),
                    callback,
                )
                self.assertEqual(name, "HOSTTEST")
                value = self._evaluate(ws, wb, row, invocations)
                self._assert_native(value, _expected_native(row["expected"]))
                self.assertEqual(len(invocations), row["calls_expected"])
                self._assert_native([args for args, _ in invocations], _expected_native(row["args_expected"]))
                self.assertEqual([caller for _, caller in invocations], [_expected_caller(c) for c in row["caller"]])
                passed += 1
        self.assertEqual(passed, len(rows), "all admitted call rows passed")

    def test_shared_registration_cases(self) -> None:
        rows = [
            row
            for row in _case_table("host_function_cases.json")["registrations"]
            if "only" not in row["spec"] or "py" in row["spec"]["only"]
        ]
        self.assertTrue(rows)
        passed = 0
        for row in rows:
            with self.subTest(row["id"]), Workbook.create_default() as wb:
                ws = wb[0]
                wb.add_sheet("Sheet2")
                spec = row["spec"]
                before = spec.get("before", {})
                if "register" in before:
                    input_record = _registration_input({"name": "HOSTTEST", **before["register"]})
                    self.assertEqual(wb.add_host_function(input_record, lambda _call: 7), input_record.name)
                if "defined_name" in before:
                    wb.set_defined_name(DefinedNameInput(name=before["defined_name"], formula="=LAMBDA(19)"))
                operation = _registration_operation(ws, wb, spec)
                if spec.get("during_callback"):
                    errors = []

                    def callback(_call):
                        try:
                            operation()
                        except Exception as error:
                            errors.append(error)
                        return 7

                    wb.add_host_function(HostFunctionInput(name="HOSTTRIGGER"), callback)
                    ws.set_formula("D5", "=HOSTTRIGGER()")
                    self.assertEqual(ws.get_value("D5"), 7)
                    self.assertEqual(len(errors), 1)

                    def raise_recorded():
                        raise errors[0]

                    self._assert_failure(raise_recorded, row["py_error"])
                elif row["py_error"]:
                    self._assert_failure(operation, row["py_error"])
                else:
                    got = operation()
                    if "expected_name" in spec:
                        got_name = got.name if isinstance(got, HostFunction) else got
                        self.assertEqual(got_name, spec["expected_name"])
                    if "expected_mode" in spec:
                        self.assertEqual(got.mode, HostFunctionMode(spec["expected_mode"]))
                    elif "expected_name" not in spec and spec.get("operation", "add") == "add":
                        self.assertEqual(got, spec.get("name", "HOSTTEST"))
                passed += 1
        self.assertEqual(passed, len(rows), "all admitted registration rows passed")

    def test_shared_async_cases(self) -> None:
        # The shared table is the parameter model: its mode, calc mode, inline versus deferred
        # settlement, finality, and formula-sharing axes are exercised without hand-picked rows.
        rows = [
            row for row in _case_table("host_function_cases.json")["async"] if "only" not in row or "py" in row["only"]
        ]
        self.assertTrue(rows)
        passed = 0
        for row in rows:
            with self.subTest(row["id"]), Workbook.create_default() as wb:
                ws = wb[0]
                wb.add_sheet("Sheet2")
                fixture = row["fixture"]
                wb.set_calc_mode(CalcMode.AUTO if fixture["calc_mode"] == "auto" else CalcMode.MANUAL)
                for cell, value in fixture.get("sheet", {}).items():
                    ws.set_value(cell, _expected_native(value))
                mode = HostFunctionMode(row["spec"]["mode"])
                invocations = []
                futures = []
                cancels = []

                def callback(call, *args):
                    invocations.append((call, args))
                    call.set_cancel_listener(lambda: cancels.append(len(invocations)))
                    inline = row.get("callback", {}).get("inline")
                    if inline is None:
                        if mode is HostFunctionMode.ASYNC:
                            future = concurrent.futures.Future()
                            futures.append(future)
                            return future
                        return None
                    value = _callback_result(inline["post"])
                    if mode is HostFunctionMode.ASYNC:
                        future = concurrent.futures.Future()
                        future.set_result(value)
                        futures.append(future)
                        return future
                    call.emit(value)
                    if inline["final"]:
                        call.end()
                    return None

                wb.add_host_function(
                    HostFunctionInput(
                        name="HOSTTEST",
                        params=[
                            HostParamInput(
                                name=f"arg{index + 1}",
                                kind=HostParamKind(param["kind"]),
                                optional=param["optional"],
                            )
                            for index, param in enumerate(row["spec"]["params"])
                        ],
                        mode=mode,
                    ),
                    callback,
                )
                for cell, formula in fixture["formulas"].items():
                    ws.set_formula(cell, formula)

                for step in row["steps"]:
                    verb, payload = next(iter(step.items()))
                    if verb == "recalc":
                        wb.recalc()
                    elif verb == "recalc_full":
                        wb.recalc_full()
                    elif verb == "read":
                        self._assert_native(ws.get_value(payload["cell"]), _expected_native(payload["expect"]))
                    elif verb == "cf":
                        self.assertIs(
                            ws.evaluate_cf_formula(payload["cell"], payload["cell"], "=HOSTTEST(1)"),
                            payload["expect"],
                        )
                    elif verb == "set_value":
                        ws.set_value(payload["cell"], _expected_native(payload["value"]))
                    elif verb == "set_formula":
                        ws.set_formula(payload["cell"], payload["formula"])
                    elif verb == "clear":
                        ws.set_value(payload["cell"], None)
                    elif verb == "insert_rows":
                        self.assertEqual(payload["sheet"], 0)
                        first = payload["at"]
                        ws.insert_rows(first, first + payload["count"] - 1)
                    elif verb == "remove":
                        wb.remove_host_function("HOSTTEST")
                    elif verb == "post":
                        self.assertEqual(payload["thread"], "caller")
                        token = payload["token"] - 1
                        value = _callback_result(payload.get("value", payload.get("array")))
                        if mode is HostFunctionMode.ASYNC:

                            def operation():
                                futures[token].set_result(value)

                        else:
                            if payload["final"]:

                                def operation():
                                    invocations[token][0].emit(value)
                                    invocations[token][0].end()

                            else:

                                def operation():
                                    invocations[token][0].emit(value)

                        self._run_post(operation, payload["status"])
                    elif verb == "end":
                        self.assertEqual(payload["thread"], "caller")
                        token = payload["token"] - 1
                        self._run_post(lambda: invocations[token][0].end(), payload["status"])
                    elif verb == "expect":
                        if "invocations" in payload:
                            self.assertEqual(len(invocations), payload["invocations"])
                        if "cancels" in payload:
                            self.assertEqual(len(cancels), payload["cancels"])
                        if "pending" in payload:
                            self.assertIs(wb.has_pending_host_calls(), payload["pending"])
                    elif verb == "destroy":
                        wb.close()
                    else:
                        self.fail(f"unknown async step: {verb}")

                self.assertEqual(len(invocations), row["invocations"])
                self.assertEqual(len(cancels), row["cancels"])
                passed += 1
        self.assertEqual(passed, len(rows), "all admitted async rows passed")

    def _run_post(self, operation, status: str) -> None:
        if status == "OK":
            operation()
            return
        expected = StatusCode[status]
        with self.assertRaises(FormulonError) as caught:
            operation()
        self.assertEqual(caught.exception.code, expected)

    def test_host_function_mode_defaults_to_sync(self) -> None:
        with Workbook.create_default() as wb:
            input_record = HostFunctionInput(name="HOSTTEST")
            wb.add_host_function(input_record, lambda _call: 7)
            self.assertIs(input_record.mode, HostFunctionMode.SYNC)
            self.assertIs(wb.get_host_function("HOSTTEST").mode, HostFunctionMode.SYNC)

    def test_has_pending_host_calls_is_allowed_inside_callback(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb[0]
            observed = []

            def callback(_call):
                observed.append(wb.has_pending_host_calls())
                future = concurrent.futures.Future()
                future.set_result(17)
                return future

            wb.add_host_function(
                HostFunctionInput(name="HOSTTEST", mode=HostFunctionMode.ASYNC),
                callback,
            )
            ws.set_formula("D5", "=HOSTTEST()")
            wb.recalc()
            wb.recalc()
            self.assertEqual(len(observed), 1)
            self.assertIs(type(observed[0]), bool)
            self._assert_native(ws.get_value("D5"), 17.0)

    def test_cancel_listener_runs_outside_call_lock(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb[0]
            observations = []
            future = concurrent.futures.Future()

            def callback(call):
                def listener():
                    acquired = []

                    def take_lock():
                        lock = _host_functions.LIB.call_lock
                        if lock.acquire(timeout=2):
                            acquired.append(True)
                            lock.release()

                    worker = threading.Thread(target=take_lock)
                    worker.start()
                    worker.join(timeout=3)
                    observations.append((bool(acquired), wb.get_calc_mode()))

                call.set_cancel_listener(listener)
                return future

            wb.add_host_function(HostFunctionInput(name="HOSTTEST", mode=HostFunctionMode.ASYNC), callback)
            ws.set_formula("D5", "=HOSTTEST()")
            wb.recalc()
            wb.remove_host_function("HOSTTEST")
            self.assertEqual(len(observations), 1)
            self.assertTrue(observations[0][0])
            self.assertIs(observations[0][1], wb.get_calc_mode())

    def test_already_done_future_posts_inside_callback(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb[0]
            wb.set_calc_mode(CalcMode.MANUAL)
            future = concurrent.futures.Future()
            future.set_result(23)
            wb.add_host_function(HostFunctionInput(name="HOSTTEST", mode=HostFunctionMode.ASYNC), lambda _call: future)
            # Manual entry makes the call; its posted result lands at the next recalc.
            ws.set_formula("D5", "=HOSTTEST()")
            self.assertIs(wb.has_pending_host_calls(), False)
            self.assertEqual(ws.get_value("D5"), ExcelError(ErrorCode.BUSY))
            wb.recalc()
            self._assert_native(ws.get_value("D5"), 23.0)

        with Workbook.create_default() as wb:
            ws = wb[0]
            wb.add_host_function(HostFunctionInput(name="HOSTTEST", mode=HostFunctionMode.ASYNC), lambda _call: 29)
            ws.set_formula("D5", "=HOSTTEST()")
            self._assert_native(ws.get_value("D5"), 29.0)

    def test_thread_pool_future_posts_from_worker(self) -> None:
        with concurrent.futures.ThreadPoolExecutor(max_workers=1) as executor, Workbook.create_default() as wb:
            ws = wb[0]
            wb.set_calc_mode(CalcMode.MANUAL)
            release = threading.Event()
            futures = []

            def result():
                release.wait()
                return 31

            def callback(_call):
                future = executor.submit(result)
                futures.append(future)
                return future

            wb.add_host_function(HostFunctionInput(name="HOSTTEST", mode=HostFunctionMode.ASYNC), callback)
            ws.set_formula("D5", "=HOSTTEST()")
            try:
                wb.recalc()
                self.assertTrue(wb.has_pending_host_calls())
            finally:
                release.set()
            self.assertEqual(futures[0].result(timeout=3), 31)
            executor.submit(lambda: None).result(timeout=3)
            wb.recalc()
            self._assert_native(ws.get_value("D5"), 31.0)

    def test_asyncio_future_posts_on_its_loop(self) -> None:
        loop = asyncio.new_event_loop()
        try:
            with Workbook.create_default() as wb:
                ws = wb[0]
                wb.set_calc_mode(CalcMode.MANUAL)
                future = loop.create_future()
                wb.add_host_function(
                    HostFunctionInput(name="HOSTTEST", mode=HostFunctionMode.ASYNC),
                    lambda _call: future,
                )
                ws.set_formula("D5", "=HOSTTEST()")
                wb.recalc()
                future.set_result(37)
                # The done callback is scheduled on the loop, so nothing is posted until it runs.
                self.assertIs(wb.has_pending_host_calls(), True)
                loop.run_until_complete(asyncio.sleep(0))
                self.assertIs(wb.has_pending_host_calls(), False)
                wb.recalc()
                self._assert_native(ws.get_value("D5"), 37.0)
        finally:
            loop.close()

    def test_coroutine_return_is_rejected(self) -> None:
        async def result():
            return 41

        with Workbook.create_default() as wb:
            ws = wb[0]
            wb.add_host_function(
                HostFunctionInput(name="HOSTTEST", mode=HostFunctionMode.ASYNC),
                lambda _call: result(),
            )
            ws.set_formula("D5", "=HOSTTEST()")
            with self.assertLogs("formulon", level="ERROR") as captured:
                value = ws.get_value("D5")
            self.assertEqual(value, ExcelError(ErrorCode.VALUE))
            self.assertTrue(
                any(
                    record.exc_info
                    and record.exc_info[0] is TypeError
                    and str(record.exc_info[1])
                    == "host function callback result must not be a coroutine in ASYNC mode; "
                    "wrap it with asyncio.ensure_future"
                    for record in captured.records
                )
            )

    def test_stream_end_without_value_and_mode_guards(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb[0]
            wb.set_calc_mode(CalcMode.MANUAL)
            wb.add_host_function(
                HostFunctionInput(name="HOSTTEST", mode=HostFunctionMode.STREAM),
                lambda call: (call.end(), None)[1],
            )
            ws.set_formula("D5", "=HOSTTEST()")
            wb.recalc()
            wb.recalc()
            self.assertEqual(ws.get_value("D5"), ExcelError(ErrorCode.BUSY))

        for mode in (HostFunctionMode.SYNC, HostFunctionMode.ASYNC):
            with self.subTest(mode=mode), Workbook.create_default() as wb:
                ws = wb[0]
                errors = []

                def callback(call):
                    for operation in (lambda: call.emit(1), call.end):
                        try:
                            operation()
                        except FormulonError as error:
                            errors.append(error.code)
                    if mode is HostFunctionMode.ASYNC:
                        future = concurrent.futures.Future()
                        future.set_result(47)
                        return future
                    return 47

                wb.add_host_function(HostFunctionInput(name="HOSTTEST", mode=mode), callback)
                ws.set_formula("D5", "=HOSTTEST()")
                ws.get_value("D5")
                self.assertEqual(errors, [StatusCode.PRECONDITION_FAILED] * 2)

    def test_cancel_listener_replacement_and_late_registration(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb[0]
            calls = []
            future = concurrent.futures.Future()
            retained = []

            def callback(call):
                retained.append(call)
                call.set_cancel_listener(lambda: calls.append("old"))
                return future

            wb.add_host_function(HostFunctionInput(name="HOSTTEST", mode=HostFunctionMode.ASYNC), callback)
            ws.set_formula("D5", "=HOSTTEST()")
            wb.recalc()
            with _host_functions.LIB._host_call_scope():
                wb.remove_host_function("HOSTTEST")
                retained[0].set_cancel_listener(lambda: calls.append("replacement"))
            self.assertEqual(calls, ["replacement"])

        with Workbook.create_default() as wb:
            ws = wb[0]
            calls = []
            retained = []

            class FutureWithoutCancel:
                def add_done_callback(self, callback):
                    self.callback = callback

                def result(self):
                    raise concurrent.futures.CancelledError

            future = FutureWithoutCancel()

            def callback(call):
                retained.append(call)
                return future

            wb.add_host_function(HostFunctionInput(name="HOSTTEST", mode=HostFunctionMode.ASYNC), callback)
            ws.set_formula("D5", "=HOSTTEST()")
            wb.recalc()
            wb.remove_host_function("HOSTTEST")
            retained[0].set_cancel_listener(lambda: calls.append("late"))
            retained[0].set_cancel_listener(lambda: calls.append("duplicate"))
            self.assertEqual(calls, ["late"])

        with Workbook.create_default() as wb:
            ws = wb[0]
            calls = []
            retained = []
            future = concurrent.futures.Future()

            def callback(call):
                retained.append(call)
                call.set_cancel_listener(lambda: calls.append("cleared"))
                return future

            wb.add_host_function(HostFunctionInput(name="HOSTTEST", mode=HostFunctionMode.ASYNC), callback)
            ws.set_formula("D5", "=HOSTTEST()")
            wb.recalc()
            with _host_functions.LIB._host_call_scope():
                wb.remove_host_function("HOSTTEST")
                retained[0].set_cancel_listener(None)
            self.assertEqual(calls, [])

        with Workbook.create_default() as wb:
            ws = wb[0]
            errors = []

            def sync_callback(call):
                # The mode is checked before the listener type, so a non-callable also reports the mode.
                for listener in (lambda: None, 5):
                    try:
                        call.set_cancel_listener(listener)
                    except FormulonError as error:
                        errors.append(error.code)
                return 1

            wb.add_host_function(HostFunctionInput(name="HOSTTEST"), sync_callback)
            ws.set_formula("D5", "=HOSTTEST()")
            self.assertEqual(ws.get_value("D5"), 1)
            self.assertEqual(errors, [StatusCode.PRECONDITION_FAILED] * 2)

    def test_default_future_cancel_runs_on_cancellation(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb[0]
            future = concurrent.futures.Future()
            cancelled = []
            original_cancel = future.cancel

            def cancel():
                cancelled.append(True)
                return original_cancel()

            future.cancel = cancel
            wb.add_host_function(
                HostFunctionInput(name="HOSTTEST", mode=HostFunctionMode.ASYNC),
                lambda _call: future,
            )
            ws.set_formula("D5", "=HOSTTEST()")
            wb.recalc()
            wb.remove_host_function("HOSTTEST")
            self.assertEqual(cancelled, [True])

        with Workbook.create_default() as wb:
            ws = wb[0]
            future = concurrent.futures.Future()
            called = []
            cancelled = []
            retained = []
            original_cancel = future.cancel

            def cancel():
                cancelled.append(True)
                return original_cancel()

            future.cancel = cancel

            def callback(call):
                retained.append(call)
                return future

            wb.add_host_function(HostFunctionInput(name="HOSTTEST", mode=HostFunctionMode.ASYNC), callback)
            ws.set_formula("D5", "=HOSTTEST()")
            wb.recalc()
            with _host_functions.LIB._host_call_scope():
                wb.remove_host_function("HOSTTEST")
                retained[0].set_cancel_listener(lambda: called.append(True))
            self.assertEqual(called, [True])
            self.assertEqual(cancelled, [])

        future = concurrent.futures.Future()
        cancelled = []
        original_cancel = future.cancel

        def cancel():
            cancelled.append(True)
            return original_cancel()

        future.cancel = cancel
        called = []

        def collect_pending_workbook():
            wb = Workbook.create_default()

            def callback(call):
                call.set_cancel_listener(lambda: called.append(wb.closed))
                return future

            wb.add_host_function(HostFunctionInput(name="HOSTTEST", mode=HostFunctionMode.ASYNC), callback)
            wb[0].set_formula("D5", "=HOSTTEST()")
            wb.recalc()
            self.assertTrue(wb.has_pending_host_calls())
            return list(wb._host_registry._records)

        # Finalisation is observed through the registry's release imports, as the collected-during-a-callback test does.
        released = []
        original_release = _host_functions._HostRegistry._release

        def recording_release(registry, record_id):
            released.append(record_id)
            original_release(registry, record_id)

        # Positive control: the cancel import does arrive, marked as garbage collection.
        original_call_cancel = _host_functions.HostCall._cancel
        with (
            mock.patch.object(_host_functions._HostRegistry, "_release", recording_release),
            mock.patch.object(
                _host_functions.HostCall, "_cancel", autospec=True, side_effect=original_call_cancel
            ) as cancel_import,
        ):
            record_ids = collect_pending_workbook()
            gc.collect()
        self.assertEqual(released, record_ids)
        self.assertEqual([entry.kwargs for entry in cancel_import.call_args_list], [{"gc_only": True}])
        self.assertEqual(called, [])
        self.assertEqual(cancelled, [])

        default_future = concurrent.futures.Future()
        default_cancelled = []
        original_default_cancel = default_future.cancel

        def cancel_default():
            default_cancelled.append(True)
            return original_default_cancel()

        default_future.cancel = cancel_default

        def collect_without_listener():
            wb = Workbook.create_default()
            wb.add_host_function(
                HostFunctionInput(name="HOSTTEST", mode=HostFunctionMode.ASYNC),
                lambda _call: default_future,
            )
            wb[0].set_formula("D5", "=HOSTTEST()")
            wb.recalc()
            return list(wb._host_registry._records)

        released.clear()
        with (
            mock.patch.object(_host_functions._HostRegistry, "_release", recording_release),
            mock.patch.object(
                _host_functions.HostCall, "_cancel", autospec=True, side_effect=original_call_cancel
            ) as cancel_import,
        ):
            record_ids = collect_without_listener()
            gc.collect()
        self.assertEqual(released, record_ids)
        self.assertEqual([entry.kwargs for entry in cancel_import.call_args_list], [{"gc_only": True}])
        self.assertEqual(default_cancelled, [])

    def test_invalid_emit_and_settlement(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb[0]
            wb.set_calc_mode(CalcMode.MANUAL)
            calls = []

            def stream(call):
                with self.assertRaises(TypeError):
                    call.emit([[1], [2, 3]])
                calls.append(call)
                return None

            wb.add_host_function(HostFunctionInput(name="HOSTTEST", mode=HostFunctionMode.STREAM), stream)
            ws.set_formula("D5", "=HOSTTEST()")
            wb.recalc()
            self.assertEqual(ws.get_value("D5"), ExcelError(ErrorCode.BUSY))
            with self.assertRaises(TypeError):
                calls[0].emit([[1], [2, 3]])
            with self.assertRaises(formulon.InvalidArgumentError):
                calls[0].emit([[0] * 16385])
            # Rows share one list, so the grid passes the element limit without allocating it.
            row = [0] * 16384
            with self.assertRaises(formulon.SecurityError) as caught:
                calls[0].emit([row] * 1025)
            self.assertEqual(caught.exception.code, StatusCode.SECURITY_RESOURCE_LIMIT)
            self.assertTrue(wb.has_pending_host_calls())
            calls[0].emit(53)
            calls[0].end()
            wb.recalc()
            self._assert_native(ws.get_value("D5"), 53.0)

        with Workbook.create_default() as wb:
            ws = wb[0]
            wb.set_calc_mode(CalcMode.MANUAL)
            future = concurrent.futures.Future()
            wb.add_host_function(
                HostFunctionInput(name="HOSTTEST", mode=HostFunctionMode.ASYNC),
                lambda _call: future,
            )
            ws.set_formula("D5", "=HOSTTEST()")
            wb.recalc()
            future.set_result(object())
            wb.recalc()
            self.assertEqual(ws.get_value("D5"), ExcelError(ErrorCode.VALUE))

        with Workbook.create_default() as wb:
            ws = wb[0]
            wb.set_calc_mode(CalcMode.MANUAL)

            class FutureWithoutResult:
                def add_done_callback(self, callback):
                    self.callback = callback

                def settle(self):
                    self.callback(self)

            future = FutureWithoutResult()
            wb.add_host_function(
                HostFunctionInput(name="HOSTTEST", mode=HostFunctionMode.ASYNC),
                lambda _call: future,
            )
            ws.set_formula("D5", "=HOSTTEST()")
            wb.recalc()
            future.settle()
            wb.recalc()
            self.assertEqual(ws.get_value("D5"), ExcelError(ErrorCode.VALUE))

    def test_unconvertible_emit_posts_nothing_and_the_stream_stays_open(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb[0]
            wb.set_calc_mode(CalcMode.MANUAL)
            calls = []
            wb.add_host_function(
                HostFunctionInput(name="HOSTTEST", mode=HostFunctionMode.STREAM),
                lambda call: calls.append(call),
            )
            ws.set_formula("D5", "=HOSTTEST()")
            wb.recalc()
            with self.assertRaises(TypeError):
                calls[0].emit(object())
            # The engine refuses a lone surrogate; the refusal leaves the call pending.
            with self.assertRaises(formulon.BindingError) as caught:
                calls[0].emit("\ud800")
            self.assertEqual(caught.exception.code, StatusCode.BINDING_UTF8ENCODING_ERROR)
            self.assertIs(wb.has_pending_host_calls(), True)
            wb.recalc()
            self.assertEqual(ws.get_value("D5"), ExcelError(ErrorCode.BUSY))
            calls[0].emit(59)
            calls[0].end()
            wb.recalc()
            self._assert_native(ws.get_value("D5"), 59.0)

    def test_refused_failure_post_is_logged_and_retried_with_the_default_diagnostic(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb[0]
            wb.set_calc_mode(CalcMode.MANUAL)

            class FailingFuture:
                def add_done_callback(self, callback):
                    self.callback = callback

                def result(self):
                    raise RuntimeError("settlement failed")

            future = FailingFuture()
            wb.add_host_function(
                HostFunctionInput(name="HOSTTEST", mode=HostFunctionMode.ASYNC),
                lambda _call: future,
            )
            ws.set_formula("D5", "=HOSTTEST()")
            wb.recalc()
            original_post = _host_functions.LIB.fm_workbook_post_host_failure

            def refuse_message(handle, token, message):
                if message:
                    return int(StatusCode.INTERNAL_ERROR)
                return original_post(handle, token, message)

            with (
                mock.patch.object(
                    _host_functions.LIB, "fm_workbook_post_host_failure", side_effect=refuse_message
                ) as post,
                self.assertLogs("formulon", level="ERROR") as captured,
            ):
                future.callback(future)
            # The refused message is retried with the engine's default diagnostic.
            self.assertEqual([entry.args[2] == 0 for entry in post.call_args_list], [False, True])
            self.assertTrue(
                any(record.exc_info and issubclass(record.exc_info[0], FormulonError) for record in captured.records)
            )
            self.assertIs(wb.has_pending_host_calls(), False)
            wb.recalc()
            self.assertEqual(ws.get_value("D5"), ExcelError(ErrorCode.VALUE))

    def test_stream_callback_returning_a_value_gives_a_cell_error(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb[0]
            cancels = []

            def stream(call):
                call.set_cancel_listener(lambda: cancels.append(True))
                return 61

            wb.add_host_function(HostFunctionInput(name="HOSTTEST", mode=HostFunctionMode.STREAM), stream)
            ws.set_formula("D5", "=HOSTTEST()")
            with self.assertLogs("formulon", level="ERROR") as captured:
                value = ws.get_value("D5")
            self.assertEqual(value, ExcelError(ErrorCode.VALUE))
            self.assertTrue(any(record.exc_info and record.exc_info[0] is TypeError for record in captured.records))
            self.assertIs(wb.has_pending_host_calls(), False)
            self.assertEqual(cancels, [True])

    def test_throwing_cancel_listener_is_logged_and_does_not_propagate(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb[0]
            future = concurrent.futures.Future()

            def listener():
                raise RuntimeError("listener failed")

            def callback(call):
                call.set_cancel_listener(listener)
                return future

            wb.add_host_function(HostFunctionInput(name="HOSTTEST", mode=HostFunctionMode.ASYNC), callback)
            ws.set_formula("D5", "=HOSTTEST()")
            wb.recalc()
            with self.assertLogs("formulon", level="ERROR") as captured:
                wb.remove_host_function("HOSTTEST")
            self.assertTrue(any(record.exc_info and record.exc_info[0] is RuntimeError for record in captured.records))
            self.assertIs(wb.has_pending_host_calls(), False)

        with Workbook.create_default() as wb:
            ws = wb[0]
            delivered = []

            def callback(call, cell):
                def listener():
                    delivered.append(cell)
                    if cell == "D5":
                        raise KeyboardInterrupt

                call.set_cancel_listener(listener)
                return concurrent.futures.Future()

            wb.add_host_function(
                HostFunctionInput(
                    name="HOSTTEST",
                    params=[HostParamInput(name="cell")],
                    mode=HostFunctionMode.ASYNC,
                ),
                callback,
            )
            ws.set_formula("D5", '=HOSTTEST("D5")')
            ws.set_formula("D6", '=HOSTTEST("D6")')
            wb.recalc()
            # An interrupting listener does not stop the other deliveries; it surfaces after them.
            with self.assertRaises(KeyboardInterrupt):
                wb.remove_host_function("HOSTTEST")
            self.assertEqual(sorted(delivered), ["D5", "D6"])
            self.assertIs(wb.has_pending_host_calls(), False)

    def test_deferred_conversion_uses_the_invocation_date_system(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb[0]
            wb.set_calc_mode(CalcMode.MANUAL)
            calls = []
            wb.add_host_function(
                HostFunctionInput(name="HOSTTEST", mode=HostFunctionMode.STREAM),
                lambda call: calls.append(call),
            )
            ws.set_formula("D5", "=HOSTTEST()")
            wb.recalc()
            wb.set_date1904(True)
            lib = _host_functions.LIB
            original_post = lib.fm_workbook_post_host_result_value
            posted = []

            def record_post(handle, token, value_ptr, is_final):
                posted.append(_host_functions.Value._from_wasm(value_ptr).number)
                return original_post(handle, token, value_ptr, is_final)

            with mock.patch.object(lib, "fm_workbook_post_host_result_value", side_effect=record_post):
                calls[0].emit(datetime.date(2000, 1, 1))
            # 2000-01-01 is serial 36526 in the 1900 system and 35064 in the 1904 system.
            self.assertEqual(posted, [36526.0])

    def test_not_found_post_is_swallowed_and_the_cancel_is_still_delivered(self) -> None:
        with Workbook.create_default() as wb:
            ws = wb[0]
            wb.set_calc_mode(CalcMode.MANUAL)
            calls = []
            cancels = []

            def stream(call):
                call.set_cancel_listener(lambda: cancels.append(True))
                calls.append(call)

            wb.add_host_function(HostFunctionInput(name="HOSTTEST", mode=HostFunctionMode.STREAM), stream)
            ws.set_formula("D5", "=HOSTTEST()")
            wb.recalc()
            with mock.patch.object(
                _host_functions.LIB,
                "fm_workbook_post_host_result_value",
                return_value=int(StatusCode.NOT_FOUND),
            ) as post:
                calls[0].emit(1)
                self.assertEqual(post.call_count, 1)
                calls[0].emit(2)
                self.assertEqual(post.call_count, 1)
            self.assertEqual(cancels, [])
            wb.remove_host_function("HOSTTEST")
            self.assertEqual(cancels, [True])

    def test_done_callback_raises_keyboardinterrupt_after_lock_release(self) -> None:
        for exception_type in (KeyboardInterrupt, SystemExit):
            with self.subTest(exception=exception_type), Workbook.create_default() as wb:
                ws = wb[0]

                lock_probes = []

                def probe_lock():
                    # Runs on another thread, so it fails to acquire while the settling thread holds the lock.
                    acquired = []

                    def take_lock():
                        lock = _host_functions.LIB.call_lock
                        if lock.acquire(timeout=2):
                            acquired.append(True)
                            lock.release()

                    probe = threading.Thread(target=take_lock)
                    probe.start()
                    probe.join(timeout=3)
                    lock_probes.append(bool(acquired))

                class InterruptFuture:
                    def __init__(self):
                        self.callback = None

                    def add_done_callback(self, callback):
                        self.callback = callback

                    def result(self):
                        probe_lock()
                        raise exception_type

                future = InterruptFuture()
                wb.set_calc_mode(CalcMode.MANUAL)
                wb.add_host_function(
                    HostFunctionInput(name="HOSTTEST", mode=HostFunctionMode.ASYNC),
                    lambda _call: future,
                )
                ws.set_formula("D5", "=HOSTTEST()")
                wb.recalc()
                raised = []

                def settle():
                    try:
                        future.callback(future)
                    except BaseException as error:
                        raised.append(error)

                worker = threading.Thread(target=settle)
                worker.start()
                worker.join(timeout=3)
                self.assertFalse(worker.is_alive())
                self.assertEqual(len(raised), 1)
                self.assertIs(type(raised[0]), exception_type)
                # result() ran without the lock, and the failure was posted before the interrupt surfaced.
                self.assertEqual(lock_probes, [True])
                wb.recalc()
                self.assertEqual(ws.get_value("D5"), ExcelError(ErrorCode.VALUE))
                self.assertIs(wb.has_pending_host_calls(), False)

        with Workbook.create_default() as wb:
            ws = wb[0]

            class InlineInterruptFuture:
                def add_done_callback(self, callback):
                    callback(self)

                def result(self):
                    raise KeyboardInterrupt

            wb.set_calc_mode(CalcMode.MANUAL)
            wb.add_host_function(
                HostFunctionInput(name="HOSTTEST", mode=HostFunctionMode.ASYNC),
                lambda _call: InlineInterruptFuture(),
            )
            # Manual entry runs the callback; an inline settlement re-raises after the export that ran it.
            with self.assertRaises(KeyboardInterrupt):
                ws.set_formula("D5", "=HOSTTEST()")
            self.assertIs(wb.has_pending_host_calls(), False)
            wb.recalc()
            self.assertEqual(ws.get_value("D5"), ExcelError(ErrorCode.VALUE))
