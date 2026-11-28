"""Synchronous host function registration and formula evaluation through the Python binding."""

from __future__ import annotations

import builtins
import concurrent.futures
import gc
import json
import math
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
    if isinstance(registration.get("params"), list):
        registration["params"] = [HostParamInput(**param) for param in registration["params"]]
    return HostFunctionInput(**registration)


def _registration_operation(ws, wb, spec):
    action = spec.get("operation", "add")
    fields = {
        key: value
        for key, value in spec.items()
        if key not in {"before", "operation", "callback", "during_callback", "only", "expected_name", "params_count"}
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
            record = wb.get_host_function(registration["name"])
            return None if record is None else record.name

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
                    self.assertEqual(
                        wb.add_host_function(HostFunctionInput(name=before["register"]), lambda _call: 7),
                        before["register"],
                    )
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
                        self.assertEqual(got, spec["expected_name"])
                    elif spec.get("operation", "add") == "add":
                        self.assertEqual(got, spec.get("name", "HOSTTEST"))
                passed += 1
        self.assertEqual(passed, len(rows), "all admitted registration rows passed")
