#!/usr/bin/env python3
"""Unit tests for Mac Excel formula and workbook-option verification."""

from __future__ import annotations

import subprocess
import sys
import unittest
from contextlib import ExitStack
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

from tools.oracle import workbook_case_schema
from tools.oracle.drivers import _locale, base, cell_result, macos_excel, windows_excel
from tools.oracle.drivers.excel_alerts import alerts_off


class CellObservationTests(unittest.TestCase):
    def test_classifier_reads_each_bridge_property_once(self) -> None:
        for raw, displayed, expected in (
            (3.0, "3", "number"),
            (None, "", "blank"),
            ("hello", "hello", "text"),
            (None, "#VALUE!", "error"),
            ("#VALUE!", "#VALUE!", "error"),
        ):
            with self.subTest(raw=raw, displayed=displayed):
                reads = {"value": 0, "text": 0}

                class Cell:
                    @property
                    def value(self):
                        reads["value"] += 1
                        if reads["value"] != 1:
                            raise AssertionError("cell value read more than once")
                        return raw

                    def get_address(self, *, external=False):
                        return "'[Book.xlsx]Sheet1'!$Z$1"

                def text(_cell):
                    reads["text"] += 1
                    return displayed

                result = cell_result.classify_value(Cell(), lambda _expression: 16, text)
                self.assertEqual(result.kind, expected)
                self.assertEqual(reads["value"], 1)
                self.assertLessEqual(reads["text"], 1)


class _FakeCell:
    def __init__(
        self,
        *,
        formula2_readback: object = "=SUM(1,2)",
        formula_readback: object = None,
        formula2_error: Exception | None = None,
        value: object = None,
    ) -> None:
        self._formula2_readback = formula2_readback
        self._formula_readback = formula_readback
        self._formula2_error = formula2_error
        self.value = value
        self.assigned_formula: object = None

    @property
    def formula2(self) -> object:
        if self._formula2_error is not None:
            raise self._formula2_error
        return self._formula2_readback

    @formula2.setter
    def formula2(self, formula: object) -> None:
        self.assigned_formula = formula

    @property
    def formula(self) -> object:
        return self._formula_readback

    def get_address(self, *, external=False):
        return "'[Book.xlsx]Sheet1'!$Z$1"


class _FakeErrorTextCell:
    """A cell whose error value the bridge coerced to None, leaving only displayed text."""

    value = None

    def __init__(self, text: str) -> None:
        self.api = type("Api", (), {"string_value": text})()

    def get_address(self, *, external=False):
        return "'[Book.xlsx]Sheet1'!$Z$1"


class _FakeAnchor:
    def __init__(
        self,
        value,
        *,
        address="'[Book.xlsx]Sheet O''Clock'!$Z$1",
        row=1,
        column=26,
        address_error=None,
        offsets=None,
    ):
        self.value = value
        self.api = SimpleNamespace(Value2=value)
        self._address = address
        self.row = row
        self.column = column
        self._address_error = address_error
        self._offsets = offsets or {}
        self.offset_calls = []

    def get_address(self, *, external=False):
        if not external:
            raise AssertionError("the oracle must request an external address")
        if self._address_error is not None:
            raise self._address_error
        return self._address

    def offset(self, row, column):
        self.offset_calls.append((row, column))
        return self._offsets[(row, column)]


class _FakeSheet:
    def __init__(self, anchor, address="Z1"):
        self.anchor = anchor
        self.address = address
        self.range_calls = []

    def range(self, address):
        self.range_calls.append(address)
        if address != self.address:
            raise AssertionError(f"unexpected worksheet access: {address!r}")
        return self.anchor


class _FakeMacApi:
    def __init__(self, value, *, cell_type=None):
        self.value = value
        self.cell_type = cell_type
        self.calls = []

    def evaluate(self, **kwargs):
        self.calls.append(kwargs)
        if self.cell_type is not None and kwargs.get("name", "").startswith("TYPE("):
            return self.cell_type
        return self.value


class _FakeWinApi:
    def __init__(self, value):
        self.value = value
        self.calls = []

    def Evaluate(self, expression):
        self.calls.append(expression)
        return self.value


class _FakeApp:
    def __init__(self, api):
        self.api = api


class _FakeDate1904Reference:
    def __init__(self, value, *, readback=None, set_error=None, get_error=None):
        self.value = value
        self._readback_follows_set = readback is None
        self.readback = value if self._readback_follows_set else readback
        self.set_error = set_error
        self.get_error = get_error
        self.set_calls = []
        self.get_calls = 0

    def set(self, value):
        self.set_calls.append(value)
        if self.set_error is not None:
            raise self.set_error
        self.value = value
        if self._readback_follows_set:
            self.readback = value

    def get(self):
        self.get_calls += 1
        if self.get_error is not None:
            raise self.get_error
        return self.readback


class _FakeWorkbook:
    def __init__(self, date_1904, sheets=None):
        self.api = type("WorkbookApi", (), {"date_1904": date_1904})()
        self.sheets = [] if sheets is None else sheets
        self.close_calls = 0

    def close(self):
        self.close_calls += 1


class _FakeIterationReference:
    def __init__(self, value=False):
        self.value = value
        self.set_calls = []

    def get(self):
        return self.value

    def set(self, value):
        self.set_calls.append(value)
        self.value = value


class _FakeSuiteApi(_FakeMacApi):
    def __init__(self, value):
        super().__init__(value)
        self.iteration = _FakeIterationReference()


class _FakeBooks:
    def __init__(self, workbook):
        self.workbook = workbook
        self.add_calls = 0

    def add(self):
        self.add_calls += 1
        return self.workbook


class _FakeSuiteApp:
    def __init__(self, workbook):
        self.api = _FakeSuiteApi(16_385)
        self.books = _FakeBooks(workbook)
        self.calculate_calls = 0

    def calculate(self):
        self.calculate_calls += 1


class _FakeWinSuiteApp:
    """Windows counterpart of :class:`_FakeSuiteApp` (COM-style API names)."""

    def __init__(self, workbook):
        self.api = _FakeWinApi(16_385)
        self.books = _FakeBooks(workbook)
        self.calculate_calls = 0

    def calculate(self):
        self.calculate_calls += 1


class MacExcelDate1904Test(unittest.TestCase):
    def test_set_date1904_sets_and_reads_back_the_apple_script_reference(self) -> None:
        date_1904 = _FakeDate1904Reference(False)

        macos_excel._set_date1904(_FakeWorkbook(date_1904), True)

        self.assertEqual(date_1904.set_calls, [True])
        self.assertEqual(date_1904.get_calls, 1)

    def test_set_date1904_rejects_a_mismatched_readback(self) -> None:
        date_1904 = _FakeDate1904Reference(False, readback=False)

        with self.assertRaisesRegex(RuntimeError, r"date_1904=True.*False"):
            macos_excel._set_date1904(_FakeWorkbook(date_1904), True)

        self.assertEqual(date_1904.set_calls, [True])
        self.assertEqual(date_1904.get_calls, 1)

    def test_set_date1904_propagates_setter_errors(self) -> None:
        date_1904 = _FakeDate1904Reference(False, set_error=ValueError("setter failed"))

        with self.assertRaisesRegex(ValueError, "setter failed"):
            macos_excel._set_date1904(_FakeWorkbook(date_1904), True)

        self.assertEqual(date_1904.get_calls, 0)

    def test_set_date1904_propagates_readback_errors(self) -> None:
        date_1904 = _FakeDate1904Reference(False, get_error=RuntimeError("readback failed"))

        with self.assertRaisesRegex(RuntimeError, "readback failed"):
            macos_excel._set_date1904(_FakeWorkbook(date_1904), True)

        self.assertEqual(date_1904.set_calls, [True])
        self.assertEqual(date_1904.get_calls, 1)


class MacExcelDate1904RouteTest(unittest.TestCase):
    def _oracle(self):
        workbook = _FakeWorkbook(_FakeDate1904Reference(False), sheets=[_FakeSheet(_FakeAnchor(1))])
        app = _FakeSuiteApp(workbook)
        oracle = object.__new__(macos_excel.ExcelOracle)
        oracle._app = app
        return oracle, app, workbook

    def test_batch_route_uses_shared_date1904_helper(self) -> None:
        oracle, app, workbook = self._oracle()

        with patch.object(macos_excel, "_set_date1904") as set_date1904:
            self.assertEqual(oracle.run_suite("batch", [], date1904=True), [])

        set_date1904.assert_called_once_with(workbook, True)
        self.assertEqual(app.books.add_calls, 1)
        self.assertEqual(workbook.close_calls, 1)

    def test_per_case_workbook_route_uses_shared_date1904_helper(self) -> None:
        oracle, app, workbook = self._oracle()
        cases = [{"id": "cross-sheet", "formula": "=1", "setup": {}}]

        with patch.object(macos_excel, "_set_date1904") as set_date1904:
            results = oracle._run_suite_per_case_workbook("suite", cases, date1904=True, iterative=False)

        self.assertEqual(results[0].kind, "number")
        set_date1904.assert_called_once_with(workbook, True)
        self.assertEqual(app.books.add_calls, 1)
        self.assertEqual(workbook.close_calls, 1)

    def test_per_case_date1904_failure_propagates_and_closes_workbook(self) -> None:
        oracle, _app, workbook = self._oracle()
        cases = [{"id": "cross-sheet", "formula": "=1", "setup": {}}]

        with patch.object(macos_excel, "_set_date1904", side_effect=RuntimeError("date flag failed")):
            with self.assertRaisesRegex(RuntimeError, "date flag failed"):
                oracle._run_suite_per_case_workbook("suite", cases, date1904=True, iterative=False)

        self.assertEqual(workbook.close_calls, 1)


class MacExcelFormulaAssignmentTest(unittest.TestCase):
    def test_retained_formula_does_not_require_byte_identical_readback(self) -> None:
        cell = _FakeCell(formula2_readback="=SUM(1, 2)")

        macos_excel._assign_formula(cell, "=SUM(1,2)", context="case retained")

        self.assertEqual(cell.assigned_formula, "=SUM(1,2)")

    def test_silent_clear_is_reported_with_case_and_formula_context(self) -> None:
        cell = _FakeCell(formula2_readback="", formula_readback="")

        with self.assertRaisesRegex(macos_excel._FormulaRetentionError, r"case rejected.*=BROKEN\(\)"):
            macos_excel._assign_formula(cell, "=BROKEN()", context="case rejected")

    def test_prefix_readback_is_reported_as_truncation_with_both_lengths(self) -> None:
        # Under the setter limit, so the readback guard is what reports it.
        sent = "=" + "+".join(f"A{i}" for i in range(1, 51))
        kept = "=" + "+".join(f"A{i}" for i in range(1, 21))
        cell = _FakeCell(formula2_readback=kept)

        with self.assertRaisesRegex(
            macos_excel._FormulaRetentionError,
            rf"only a prefix.*sent {len(sent)} characters, read back {len(kept)}",
        ):
            macos_excel._assign_formula(cell, sent, context="case long chain")

    def test_formula_over_the_setter_limit_is_refused_before_the_set(self) -> None:
        sent = "=SUM(" + ",".join("1" for _ in range(255)) + ")"
        # The shape Excel returns: the first 255 characters with the parenthesis closed.
        cell = _FakeCell(formula2_readback=sent[:255] + ")")

        with self.assertRaisesRegex(
            macos_excel._FormulaTooLongError, rf"case long sum.*{len(sent)} UTF-16 units, limit 255"
        ):
            macos_excel._assign_formula(cell, sent, context="case long sum")

        self.assertIsNone(cell.assigned_formula)

    def test_formula_at_the_setter_limit_is_assigned(self) -> None:
        sent = "=" + "1+" * 126 + "11"
        self.assertEqual(len(sent), macos_excel.APPLEEVENT_FORMULA_MAX_UNITS)
        cell = _FakeCell(formula2_readback=sent)

        macos_excel._assign_formula(cell, sent, context="case at limit")

        self.assertEqual(cell.assigned_formula, sent)

    def test_setter_limit_counts_utf16_units(self) -> None:
        # 127 supplementary characters inside a string literal: 133 code points, 260 UTF-16 units.
        sent = '="' + "\U0001f600" * 127 + '"&""'
        cell = _FakeCell(formula2_readback=sent)

        with self.assertRaises(macos_excel._FormulaTooLongError):
            macos_excel._assign_formula(cell, sent, context="case wide text")

        self.assertIsNone(cell.assigned_formula)

    def test_shorter_readback_that_is_not_a_prefix_is_accepted_as_canonicalisation(self) -> None:
        # Excel may drop insignificant whitespace, which shortens the readback
        # without dropping the tail. That is retention, not truncation.
        cell = _FakeCell(formula2_readback="=SUM(1,2)")

        macos_excel._assign_formula(cell, "=SUM(1, 2)", context="case canonicalised")

        self.assertEqual(cell.assigned_formula, "=SUM(1, 2)")

    def test_retained_formula_can_calculate_to_an_empty_read_back(self) -> None:
        cell = _FakeCell(formula2_readback='=IF(FALSE,1,"")', value="")

        macos_excel._assign_formula(cell, '=IF(FALSE,1,"")', context="case blank-result")

        result = macos_excel._classify_value(cell, lambda _expression: 2)
        self.assertEqual((result.kind, result.value), ("text", ""))

    def test_empty_read_back_is_split_into_empty_text_and_blank_by_type(self) -> None:
        # The Mac bridge reads "" and a blank cell identically; TYPE() is the arbiter.
        for value in ("", None):
            for type_code, expected in ((2, ("text", "")), (1, ("blank", None))):
                with self.subTest(value=value, type_code=type_code):
                    anchor = _FakeAnchor(value)
                    calls = []

                    def evaluate(expression, type_code=type_code):
                        calls.append(expression)
                        return type_code

                    result = macos_excel._classify_value(anchor, evaluate)
                    self.assertEqual((result.kind, result.value), expected)
                    self.assertEqual(calls, ["TYPE('[Book.xlsx]Sheet O''Clock'!$Z$1)"])

    def test_non_empty_value_does_not_probe_type(self) -> None:
        def evaluate(expression):
            raise AssertionError(f"unexpected probe: {expression}")

        for value, kind in ((0, "number"), ("x", "text"), (False, "bool")):
            with self.subTest(value=value):
                self.assertEqual(macos_excel._classify_value(_FakeAnchor(value), evaluate).kind, kind)

    def test_formula_readback_falls_back_when_formula2_is_unavailable(self) -> None:
        cell = _FakeCell(
            formula2_readback="",
            formula_readback="=SUM(1, 2)",
            formula2_error=AttributeError("formula2 is unavailable"),
        )

        macos_excel._assign_formula(cell, "=SUM(1,2)", context="case fallback")

    def test_formula2_assignment_exception_propagates_without_fallback(self) -> None:
        class SetterFailureCell(_FakeCell):
            @property
            def formula2(self) -> object:
                return "=SUM(1,2)"

            @formula2.setter
            def formula2(self, formula: object) -> None:
                raise ValueError("formula2 setter failed")

        with self.assertRaisesRegex(ValueError, "formula2 setter failed"):
            macos_excel._assign_formula(SetterFailureCell(), "=SUM(1,2)", context="case setter-error")


class ErrorSetupTest(unittest.TestCase):
    def test_error_is_entered_as_a_constant(self) -> None:
        cell = _FakeCell(formula2_readback="#N/A")

        macos_excel._write_cell(SimpleNamespace(range=lambda addr: cell), "A1", {"kind": "error", "code": "#N/A"})

        self.assertEqual(cell.assigned_formula, "#N/A")

    def test_a_readback_other_than_the_constant_is_rejected(self) -> None:
        cell = _FakeCell(formula2_readback="")

        with self.assertRaisesRegex(macos_excel._FormulaRetentionError, r"#DIV/0!"):
            macos_excel._write_cell(
                SimpleNamespace(range=lambda addr: cell), "A1", {"kind": "error", "code": "#DIV/0!"}
            )

    def test_an_error_with_no_constant_spelling_is_refused(self) -> None:
        cell = _FakeCell()

        with self.assertRaisesRegex(ValueError, r"#SPILL!"):
            macos_excel._write_cell(
                SimpleNamespace(range=lambda addr: cell), "A1", {"kind": "error", "code": "#SPILL!"}
            )
        self.assertIsNone(cell.assigned_formula)


class FormulaPlacementTest(unittest.TestCase):
    """The `formula_cell` override reaches both driver routes."""

    def _oracle(self, sheet):
        workbook = _FakeWorkbook(_FakeDate1904Reference(False), sheets=[sheet])
        app = _FakeSuiteApp(workbook)
        oracle = object.__new__(macos_excel.ExcelOracle)
        oracle._app = app
        return oracle

    def test_absent_override_keeps_the_historical_z1_placement(self) -> None:
        self.assertEqual(base.case_formula_cell({"id": "c"}), "Z1")
        self.assertEqual(base.case_formula_cell({"id": "c", "formula_cell": None}), "Z1")

    def test_override_is_upper_cased_and_trimmed(self) -> None:
        self.assertEqual(base.case_formula_cell({"id": "c", "formula_cell": " aa5 "}), "AA5")

    def test_unusable_override_raises_instead_of_silently_falling_back(self) -> None:
        for value in ("", "   ", 5, ["Z1"]):
            with self.subTest(value=value), self.assertRaisesRegex(ValueError, "unusable formula_cell"):
                base.case_formula_cell({"id": "c", "formula_cell": value})

    def test_batch_route_writes_and_reads_the_declared_cell(self) -> None:
        sheet = _FakeSheet(_FakeAnchor(7), address="AA5")
        oracle = self._oracle(sheet)

        results = oracle.run_suite("placement", [{"id": "p", "formula": "=A:A", "formula_cell": "AA5", "setup": {}}])

        self.assertEqual([(r.kind, r.value) for r in results], [("number", 7.0)])
        self.assertEqual(set(sheet.range_calls), {"AA5"})
        self.assertEqual(sheet.anchor.formula2, "=A:A")

    def test_per_case_workbook_route_writes_and_reads_the_declared_cell(self) -> None:
        sheet = _FakeSheet(_FakeAnchor(7), address="AA5")
        oracle = self._oracle(sheet)
        cases = [{"id": "p", "formula": "=A:A", "formula_cell": "AA5", "setup": {}}]

        results = oracle._run_suite_per_case_workbook("placement", cases, date1904=False, iterative=False)

        self.assertEqual([(r.kind, r.value) for r in results], [("number", 7.0)])
        self.assertIn("AA5", sheet.range_calls)

    def test_windows_batch_route_honours_the_same_override(self) -> None:
        sheet = _FakeSheet(_FakeAnchor(7), address="AA5")
        workbook = _FakeWorkbook(_FakeDate1904Reference(False), sheets=[sheet])
        oracle = object.__new__(windows_excel.WindowsExcelOracle)
        oracle._app = _FakeWinSuiteApp(workbook)

        results = oracle.run_suite("placement", [{"id": "p", "formula": "=A:A", "formula_cell": "AA5", "setup": {}}])

        self.assertEqual([(r.kind, r.value) for r in results], [("number", 7.0)])
        self.assertEqual(set(sheet.range_calls), {"AA5"})

    def test_malformed_override_is_skipped_with_a_reason(self) -> None:
        sheet = _FakeSheet(_FakeAnchor(7), address="AA5")
        oracle = self._oracle(sheet)

        results = oracle.run_suite("placement", [{"id": "p", "formula": "=A:A", "formula_cell": "", "setup": {}}])

        self.assertEqual(results[0].kind, "skipped")
        self.assertIn("unusable formula_cell", results[0].value)


class ShapeCaptureTest(unittest.TestCase):
    """`capture: shape` records shape plus samples instead of every cell."""

    def test_samples_are_none_for_the_default_cell_walk(self) -> None:
        self.assertIsNone(base.case_shape_samples({"id": "c"}))
        self.assertIsNone(base.case_shape_samples({"id": "c", "capture": "cells"}))

    def test_samples_are_upper_cased(self) -> None:
        self.assertEqual(
            base.case_shape_samples({"id": "c", "capture": "shape", "samples": [" z1 ", "aa5"]}),
            ["Z1", "AA5"],
        )

    def test_shape_capture_without_samples_raises(self) -> None:
        for case in (
            {"id": "c", "capture": "shape"},
            {"id": "c", "capture": "shape", "samples": []},
            {"id": "c", "capture": "shape", "samples": ["Z1", 5]},
        ):
            with self.subTest(case=case), self.assertRaisesRegex(ValueError, "samples"):
                base.case_shape_samples(case)

    def test_unknown_capture_mode_raises(self) -> None:
        with self.assertRaisesRegex(ValueError, "unknown capture mode"):
            base.case_shape_samples({"id": "c", "capture": "everything"})

    def test_shape_capture_reads_only_the_declared_cells(self) -> None:
        # A shape far above the cell-walk ceiling: the probe must accept it
        # and the driver must read exactly the sampled addresses.
        anchor = _FakeAnchor(1)
        sheet = _FakeSheet(anchor, address="Z1")
        sheet.anchor = anchor
        cells = {"Z1": _FakeCell(value=1), "Z2": _FakeCell(value=2)}

        def range_(address):
            sheet.range_calls.append(address)
            if address == "Z1":
                return anchor
            return cells[address]

        sheet.range = range_  # type: ignore[method-assign]
        encoded = 1_048_576 * 16_384 + 1
        result = macos_excel._classify_shape_result(_FakeApp(_FakeMacApi(encoded)), sheet, "Z1", ["Z1", "Z2"])

        self.assertEqual(result.kind, "array_shape")
        self.assertEqual(result.array_shape, [1_048_576, 1])
        self.assertEqual(result.value, {"Z1": 1.0, "Z2": 2.0})
        # One probe read plus one read per sample; no walk of the spill.
        self.assertEqual(sheet.range_calls, ["Z1", "Z1", "Z2"])

    def test_cell_walk_still_refuses_a_shape_past_the_ceiling(self) -> None:
        anchor = _FakeAnchor(1)
        with self.assertRaisesRegex(base.SpillShapeProbeError, "capture ceiling"):
            base.probe_spill_shape(lambda _expression: 16_384 + base.MAX_CAPTURE_CELLS + 1, anchor)
        # The same shape is accepted when the caller opts out because it
        # reads a fixed sample list rather than walking.
        self.assertEqual(
            base.probe_spill_shape(lambda _expression: 16_384 + base.MAX_CAPTURE_CELLS + 1, anchor, max_cells=None),
            (1, base.MAX_CAPTURE_CELLS + 1),
        )


class SpillShapeProbeTest(unittest.TestCase):
    def test_decode_one_by_one_two_by_three_and_grid_edge(self) -> None:
        self.assertEqual(base.decode_spill_shape_probe(16_385), (1, 1))
        self.assertEqual(base.decode_spill_shape_probe(2 * 16_384 + 3), (2, 3))
        self.assertEqual(base.decode_spill_shape_probe(1_048_576 * 16_384 + 16_384), (1_048_576, 16_384))

    def test_decode_rejects_bool_nonfinite_fraction_zero_and_out_of_grid(self) -> None:
        for value in (True, float("nan"), float("inf"), 16_385.5, 0, -1, 16_384, 1_048_577 * 16_384 + 1):
            with self.subTest(value=value), self.assertRaises(base.SpillShapeProbeError):
                base.decode_spill_shape_probe(value)

    def test_probe_evaluates_once_and_preserves_external_address(self) -> None:
        anchor = _FakeAnchor(1)
        calls = []

        def evaluate(expression):
            calls.append(expression)
            return 2 * 16_384 + 3

        shape = base.probe_spill_shape(evaluate, anchor)
        self.assertEqual(shape, (2, 3))
        self.assertEqual(len(calls), 1)

    def test_invalid_external_address_is_rejected_before_evaluate(self) -> None:
        cases = (
            {"label": "get_address exception", "address_error": RuntimeError("address unavailable")},
            {"label": "none", "address": None},
            {"label": "empty", "address": ""},
            {"label": "whitespace", "address": "   "},
            {"label": "non-string", "address": 123},
        )
        for case in cases:
            with self.subTest(case=case["label"]):
                anchor = _FakeAnchor(1, **{key: value for key, value in case.items() if key != "label"})
                calls = []
                with self.assertRaises(base.SpillShapeProbeError):
                    base.probe_spill_shape(calls.append, anchor)
                self.assertEqual(calls, [])

    def test_probe_expression_and_evaluator_call_are_exact(self) -> None:
        anchor = _FakeAnchor(1)
        calls = []

        def evaluate(expression):
            calls.append(expression)
            return 2 * 16_384 + 3

        self.assertEqual(base.probe_spill_shape(evaluate, anchor), (2, 3))
        self.assertEqual(
            calls,
            ["ROWS('[Book.xlsx]Sheet O''Clock'!$Z$1#)*16384+COLUMNS('[Book.xlsx]Sheet O''Clock'!$Z$1#)"],
        )

    def test_anchor_edges_accept_exact_fit_and_reject_overflow(self) -> None:
        def evaluate(value):
            return lambda _expression: value

        last_cell = _FakeAnchor(1, row=1_048_576, column=16_384)
        self.assertEqual(base.probe_spill_shape(evaluate(16_385), last_cell), (1, 1))

        inner_edge = _FakeAnchor(1, row=1_048_575, column=16_383)
        self.assertEqual(base.probe_spill_shape(evaluate(2 * 16_384 + 2), inner_edge), (2, 2))

        with self.assertRaisesRegex(base.SpillShapeProbeError, "does not fit"):
            base.probe_spill_shape(evaluate(2 * 16_384 + 1), last_cell)
        with self.assertRaisesRegex(base.SpillShapeProbeError, "does not fit"):
            base.probe_spill_shape(evaluate(16_386), _FakeAnchor(1, row=1, column=16_384))

    def test_anchor_coordinates_are_strict_and_invalid_coordinates_skip_evaluate(self) -> None:
        for name, value in (
            ("row", True),
            ("row", 1.0),
            ("row", 0),
            ("row", 1_048_577),
            ("column", False),
            ("column", 26.0),
            ("column", 0),
            ("column", 16_385),
        ):
            anchor = _FakeAnchor(1)
            setattr(anchor, name, value)
            calls = []
            with self.subTest(name=name, value=value), self.assertRaises(base.SpillShapeProbeError):
                base.probe_spill_shape(calls.append, anchor)
            self.assertEqual(calls, [])

    def test_capture_ceiling_rejects_valid_but_huge_shape_before_offset_loop(self) -> None:
        anchor = _FakeAnchor(1)
        with self.assertRaisesRegex(base.SpillShapeProbeError, "capture ceiling"):
            base.probe_spill_shape(lambda _expression: 16_384 + base.MAX_CAPTURE_CELLS + 1, anchor)

        # The classifier must reject before it asks a worksheet for any
        # offset cell; the fake anchor intentionally has no such cells.
        with self.assertRaisesRegex(base.SpillShapeProbeError, "capture ceiling"):
            macos_excel._classify_result_cell(
                _FakeApp(_FakeMacApi(16_384 + base.MAX_CAPTURE_CELLS + 1)), _FakeSheet(anchor)
            )

    def test_mac_and_windows_adapters_use_their_application_evaluate_shape(self) -> None:
        anchor = _FakeAnchor(1)
        mac_api = _FakeMacApi(16_385)
        win_api = _FakeWinApi(16_385)

        self.assertEqual(macos_excel._evaluate_spill_shape(_FakeApp(mac_api), anchor), (1, 1))
        self.assertEqual(windows_excel._evaluate_spill_shape(_FakeApp(win_api), anchor), (1, 1))
        self.assertEqual(len(mac_api.calls), 1)
        self.assertEqual(list(mac_api.calls[0]), ["name"])
        self.assertEqual(len(win_api.calls), 1)
        self.assertEqual(win_api.calls[0], mac_api.calls[0]["name"])

    def test_scalar_error_and_blank_are_classified_without_sheet_mutation(self) -> None:
        for value, expected in ((7, "number"), ("#VALUE!", "error"), (None, "blank")):
            with self.subTest(value=value):
                anchor = _FakeAnchor(value)
                sheet = _FakeSheet(anchor)
                app = _FakeApp(_FakeMacApi(16_385, cell_type=16))
                result = macos_excel._classify_result_cell(app, sheet)
                self.assertEqual(result.kind, expected)

    def test_array_is_row_major_and_does_not_write_clear_or_calculate(self) -> None:
        cells = {
            (0, 0): _FakeCell(value=1),
            (0, 1): _FakeCell(value=2),
            (0, 2): _FakeCell(value=3),
            (1, 0): _FakeCell(value=4),
            (1, 1): _FakeCell(value=5),
            (1, 2): _FakeCell(value=6),
        }
        anchor = _FakeAnchor(1, offsets=cells)
        sheet = _FakeSheet(anchor)
        result = macos_excel._classify_result_cell(_FakeApp(_FakeMacApi(2 * 16_384 + 3)), sheet)
        self.assertEqual(result.kind, "array")
        self.assertEqual(result.array_shape, [2, 3])
        self.assertEqual(result.value, [1.0, 2.0, 3.0, 4.0, 5.0, 6.0])
        self.assertEqual(len(anchor.offset_calls), 6)

    def test_probe_failure_is_a_distinct_error_for_suite_skip(self) -> None:
        anchor = _FakeAnchor(1)

        with self.assertRaises(base.SpillShapeProbeError):
            base.probe_spill_shape(lambda _expression: (_ for _ in ()).throw(RuntimeError("automation")), anchor)

    def test_windows_driver_is_importable_without_xlwings(self) -> None:
        # Importing the Windows adapter must remain possible on Mac/Linux so
        # these fake tests can exercise its COM call shape without xlwings.
        self.assertTrue(hasattr(windows_excel, "_evaluate_spill_shape"))


class _FakeLocalizingCell:
    """A cell whose value assignment parses number-looking text, like Excel."""

    def __init__(self):
        self.value = None
        self.formula2 = None

    def __setattr__(self, name, value):
        if name == "value" and isinstance(value, str) and value.replace(".", "", 1).isdigit():
            value = float(value)
        object.__setattr__(self, name, value)


class _FakeLocalizingSheet:
    def __init__(self):
        self.cell = _FakeLocalizingCell()

    def range(self, _address):
        return self.cell


class MacExcelLocaleTest(unittest.TestCase):
    def test_number_looking_text_is_reentered_behind_a_prefix(self) -> None:
        sheet = _FakeLocalizingSheet()
        macos_excel._write_cell(sheet, "A1", {"kind": "text", "value": "1.25"})
        self.assertEqual(sheet.cell.formula2, "'1.25")

    def test_plain_text_keeps_the_value_assignment(self) -> None:
        sheet = _FakeLocalizingSheet()
        macos_excel._write_cell(sheet, "A1", {"kind": "text", "value": "abc"})
        self.assertEqual(sheet.cell.value, "abc")
        self.assertIsNone(sheet.cell.formula2)

    def test_evaluate_uses_the_recorded_local_function_names(self) -> None:
        api = _FakeMacApi(1)
        app = _FakeApp(api)
        names = {"ROWS": "ZEILEN", "COLUMNS": "SPALTEN", "TYPE": "TYP"}
        with patch.dict(macos_excel._LOCAL_FUNCTION_NAMES, {id(app): names}):
            macos_excel._app_evaluate(app)("ROWS([B]TYPE!$Z$1#)*16384+COLUMNS([B]TYPE!$Z$1#)")
        self.assertEqual(api.calls, [{"name": "ZEILEN([B]TYPE!$Z$1#)*16384+SPALTEN([B]TYPE!$Z$1#)"}])

    def test_evaluate_rewrites_error_type_without_touching_type(self) -> None:
        api = _FakeMacApi(1)
        app = _FakeApp(api)
        names = {"TYPE": "TYP", "ERROR.TYPE": "FEHLER.TYP"}
        with patch.dict(macos_excel._LOCAL_FUNCTION_NAMES, {id(app): names}):
            macos_excel._app_evaluate(app)("ERROR.TYPE(A1)+TYPE(A1)")
        self.assertEqual(api.calls, [{"name": "FEHLER.TYP(A1)+TYP(A1)"}])

    def test_unknown_localized_error_text_is_resolved_through_error_type(self) -> None:
        cell = _FakeErrorTextCell("#\u00dcBERLAUF!")
        calls = []

        def evaluate(expression):
            calls.append(expression)
            return 16 if expression.startswith("TYPE(") else 9

        result = macos_excel._classify_value(cell, evaluate)
        self.assertEqual((result.kind, result.error_code), ("error", "#SPILL!"))
        self.assertEqual(calls, ["TYPE('[Book.xlsx]Sheet1'!$Z$1)", "ERROR.TYPE('[Book.xlsx]Sheet1'!$Z$1)"])

    def test_error_spelled_text_is_told_from_the_error_by_type(self) -> None:
        # VALUETOTEXT(#N/A) reads back exactly like =NA(); only the cell's TYPE tells them apart.
        for raw, displayed in (("#N/A", "#N/A"), ("#\u30b9\u30d4\u30eb!", "#\u30b9\u30d4\u30eb!")):
            for cell_type, expected in ((16, "error"), (2, "text")):
                with self.subTest(raw=raw, cell_type=cell_type):
                    cell = _FakeErrorTextCell(displayed)
                    cell.value = raw
                    result = macos_excel._classify_value(cell, lambda e, t=cell_type: t if e.startswith("TYPE(") else 7)
                    self.assertEqual(result.kind, expected)
                    if expected == "text":
                        self.assertEqual(result.value, raw)

    def test_error_spelled_display_of_a_non_error_keeps_its_value(self) -> None:
        # A custom format can render a number as "#N/A"; TYPE 1 says it is no error.
        for raw, cell_type, expected in ((5.0, 1, "number"), (True, 4, "bool")):
            with self.subTest(raw=raw):
                cell = _FakeErrorTextCell("#N/A")
                cell.value = raw
                result = macos_excel._classify_value(cell, lambda e, t=cell_type: t if e.startswith("TYPE(") else 7)
                self.assertEqual((result.kind, result.value), (expected, raw))

    def test_text_cell_read_without_its_string_is_not_guessed(self) -> None:
        cell = _FakeErrorTextCell("#N/A")
        cell.value = None
        with self.assertRaises(cell_result.HarnessCannotCapture):
            macos_excel._classify_value(cell, lambda e: 2 if e.startswith("TYPE(") else 7)
        cell.value = None
        result = macos_excel._classify_value(cell, lambda e: 16 if e.startswith("TYPE(") else 7)
        self.assertEqual((result.kind, result.error_code), ("error", "#N/A"))

    def test_error_spelled_value_without_a_type_is_not_guessed(self) -> None:
        cell = _FakeErrorTextCell("#DIV/0!")
        cell.value = "#DIV/0!"
        for evaluate in (None, lambda _expression: "x"):
            with self.assertRaises(cell_result.HarnessCannotCapture):
                macos_excel._classify_value(cell, evaluate)

    def test_error_spelled_array_element_is_not_guessed(self) -> None:
        with self.assertRaises(cell_result.HarnessCannotCapture):
            cell_result.classify_python_scalar("#N/A")
        self.assertEqual(cell_result.classify_python_scalar("n/a").kind, "text")

    def test_unresolvable_error_text_raises_instead_of_recording_blank(self) -> None:
        with self.assertRaises(RuntimeError):
            macos_excel._classify_value(_FakeErrorTextCell("#XYZ!"), lambda _expression: 0)
        with self.assertRaises(RuntimeError):
            macos_excel._classify_value(_FakeErrorTextCell("#XYZ!"), None)

    def test_column_overflow_hashes_keep_the_read_value(self) -> None:
        cell = _FakeErrorTextCell("##########")
        cell.value = True
        result = macos_excel._classify_value(cell, lambda _expression: 0)
        self.assertEqual((result.kind, result.value), ("bool", True))

    def test_mac_locale_joins_language_and_region(self) -> None:
        values = {
            ("com.microsoft.Excel", "AppleLanguages"): "zh-Hans",
            ("com.microsoft.Excel", "AppleLocale"): None,
            ("-g", "AppleLanguages"): "ja-JP",
            ("-g", "AppleLocale"): "zh_CN@calendar=gregorian",
        }
        with patch.object(_locale, "_read_default", lambda domain, key: values[(domain, key)]):
            self.assertEqual(_locale.detect_mac_excel_locale(), "zh-CN")


class _Ref:
    """An AppleScript property reference: `get` / `set`, recording each set."""

    def __init__(self, value=None, log=None, name=""):
        self.value = value
        self._log = log
        self._name = name

    def get(self):
        return self.value

    def set(self, value):
        if self._log is not None:
            self._log.append((self._name, value))
        self.value = value


_KEYWORDS = SimpleNamespace(
    portrait="portrait",
    landscape="landscape",
    page_break_manual="manual",
    horizontal_page_break="h",
    vertical_page_break="v",
)


class _FakePageSetup:
    def __init__(self, log):
        names = ("page_orientation", "zoom", "fit_to_pages_wide", "fit_to_pages_tall", "print_area")
        for name in names + ("print_title_rows", "print_title_columns"):
            setattr(self, name, _Ref(None, log, name))
        self.zoom.value = 100
        self.page_orientation.value = "portrait"
        self.fit_to_pages_wide.value = 1
        self.fit_to_pages_tall.value = 1
        for key in ("left", "right", "top", "bottom", "header", "footer"):
            setattr(self, f"{key}_margin", _Ref(36.0))


class _FakeBreak:
    def __init__(self, row=None, col=None):
        self.location = SimpleNamespace(first_row_index=_Ref(row), first_column_index=_Ref(col))


class _FakeBreaks:
    def __init__(self, items):
        self._items = items

    def __getitem__(self, index):
        return self._items[index - 1]


class _FakeAxis:
    def __init__(self, log, kind):
        self._log = log
        self._kind = kind

    def __getitem__(self, index):
        return SimpleNamespace(page_break=_Ref(None, self._log, f"{self._kind}{index}.page_break"))


class _FakeFont:
    def __init__(self, log):
        self.name = _Ref("游ゴシック", log, "font.name")
        self.font_size = _Ref(12, log, "font.size")


class _FakePrintWorksheetApi:
    def __init__(self, log, h=(), v=()):
        self.page_setup_object = _FakePageSetup(log)
        self.horizontal_page_breaks = _FakeBreaks([_FakeBreak(row=r) for r in h])
        self.vertical_page_breaks = _FakeBreaks([_FakeBreak(col=c) for c in v])
        self.rows = _FakeAxis(log, "row")
        self.columns = _FakeAxis(log, "col")
        font = _FakeFont(log)
        self.cells = {"A1": SimpleNamespace(style_object=SimpleNamespace(font_object=font))}
        self._counts = {"h": len(h), "v": len(v)}

    def count(self, each):
        return self._counts[each]


class _FakeRange:
    def __init__(self, sheet, address):
        self._sheet = sheet
        self.address = address

    @property
    def column_width(self):
        return self._sheet.widths.get(self.address, 10.0)

    @column_width.setter
    def column_width(self, value):
        self._sheet.log.append(("column_width", self.address, value))
        if not self._sheet.reject:
            self._sheet.widths[self.address] = value

    @property
    def row_height(self):
        return self._sheet.heights.get(self.address, 15.0)

    @row_height.setter
    def row_height(self, value):
        self._sheet.log.append(("row_height", self.address, value))
        self._sheet.heights[self.address] = value

    width = 185.0
    height = 15.0


class _FakePrintSheet:
    def __init__(self, log, name="Sheet1", h=(), v=(), reject=False):
        self.name = name
        self.log = log
        self.widths = {}
        self.heights = {}
        self.reject = reject
        self.api = _FakePrintWorksheetApi(log, h, v)

    def range(self, address):
        return _FakeRange(self, address)


class MacPrintPathTest(unittest.TestCase):
    def setUp(self) -> None:
        patcher = patch.object(macos_excel, "_keywords", lambda: _KEYWORDS)
        patcher.start()
        self.addCleanup(patcher.stop)
        self.log = []

    def test_scale_resets_to_zoom_100_before_applying(self) -> None:
        sheet = _FakePrintSheet(self.log)
        macos_excel._apply_page_setup(sheet, {"orientation": "landscape", "paper": 9, "scale": 50})
        self.assertEqual(self.log, [("page_orientation", "landscape"), ("zoom", 100), ("zoom", 50)])

    def test_fit_turns_zoom_off_and_leaves_an_unset_axis_unconstrained(self) -> None:
        sheet = _FakePrintSheet(self.log)
        macos_excel._apply_page_setup(sheet, {"orientation": "portrait", "fit_to_width": 1, "fit_to_height": 0})
        self.assertEqual(
            self.log[1:],
            [("zoom", 100), ("zoom", False), ("fit_to_pages_wide", 1), ("fit_to_pages_tall", 32767)],
        )

    def test_a_paper_other_than_a4_is_refused(self) -> None:
        with self.assertRaises(RuntimeError):
            macos_excel._apply_page_setup(_FakePrintSheet(self.log), {"orientation": "portrait", "paper": 1})

    def test_axis_sizes_address_spans_and_rows_as_ranges(self) -> None:
        sheet = _FakePrintSheet(self.log)
        macos_excel._apply_axis_size(sheet, "column", "A:H", 30.0)
        macos_excel._apply_axis_size(sheet, "row", "1", 80.0)
        self.assertEqual(self.log, [("column_width", "A:H", 30.0), ("row_height", "1:1", 80.0)])

    def test_axis_size_excel_did_not_take_is_refused(self) -> None:
        with self.assertRaises(RuntimeError):
            macos_excel._apply_axis_size(_FakePrintSheet(self.log, reject=True), "column", "A:H", 30.0)

    def test_breaks_are_read_by_index_and_reported_zero_based(self) -> None:
        sheet = _FakePrintSheet(self.log, h=(31, 11), v=(3, 5, 7))
        self.assertEqual(macos_excel._read_breaks(sheet.api), ([10, 30], [2, 4, 6]))

    def test_readback_derives_pages_for_one_area_only(self) -> None:
        sheet = _FakePrintSheet(self.log, v=(3, 5, 7))
        wb = SimpleNamespace(sheets=[sheet])
        result = macos_excel._apply_and_read_print(wb, {"sheet": "Sheet1", "print_area": "A1:H30"})
        self.assertEqual((result["print_area"], result["v_breaks"], result["pages"]), ("A1:H30", [2, 4, 6], 4))
        self.assertEqual(result["applied_page_setup"]["zoom"], 100)
        self.assertEqual(result["applied_page_setup"]["fit_to_width"], False)
        self.assertEqual(len(result["applied_geometry"]["column_widths_pt"]), 8)

        multi = _FakePrintSheet(self.log, v=(3,))
        result = macos_excel._apply_and_read_print(
            SimpleNamespace(sheets=[multi]), {"sheet": "Sheet1", "print_area": "A1:H6,A9:H14"}
        )
        self.assertIsNone(result["pages"])

    def test_manual_breaks_mark_the_row_and_column(self) -> None:
        sheet = _FakePrintSheet(self.log)
        macos_excel._apply_and_read_print(
            SimpleNamespace(sheets=[sheet]),
            {"sheet": "Sheet1", "print_area": "A1:F12", "manual_breaks": {"rows": [3], "cols": ["F"]}},
        )
        self.assertIn(("row3.page_break", "manual"), self.log)
        self.assertIn(("col6.page_break", "manual"), self.log)

    def test_page_setup_is_applied_before_the_content(self) -> None:
        order = []
        sheet = _FakePrintSheet(self.log)
        wb = SimpleNamespace(sheets=[sheet], close=lambda: order.append("close"))
        oracle = object.__new__(macos_excel.ExcelOracle)
        oracle._app = SimpleNamespace(books=SimpleNamespace(add=lambda: wb))
        with (
            patch.object(macos_excel, "_pin_normal_font", lambda _wb: order.append("font")),
            patch.object(macos_excel, "_apply_page_setup", lambda _sht, _setup: order.append("page_setup")),
            patch.object(
                macos_excel.ExcelOracle, "_build_workbook_sheets", lambda _self, _wb, _case: order.append("content")
            ),
            patch.object(macos_excel, "_apply_and_read_print", lambda _wb, _spec: order.append("read") or {}),
        ):
            oracle._run_print_case(
                {"id": "c", "sheets": {"Sheet1": {}}}, {"sheet": "Sheet1", "page_setup": {"scale": 50}}
            )
        self.assertEqual(order, ["font", "page_setup", "content", "read", "close"])


class MacWorkbookBlockRefusalTest(unittest.TestCase):
    _ROUNDTRIP = {"base_case": "b", "edits": []}

    def setUp(self) -> None:
        self.oracle = object.__new__(macos_excel.ExcelOracle)
        self.printed = []
        patcher = patch.object(
            macos_excel.ExcelOracle, "_run_print_case", lambda _self, case, _spec: self.printed.append(case["id"]) or {}
        )
        patcher.start()
        self.addCleanup(patcher.stop)

    def test_every_schema_block_is_captured_or_refused_by_name(self) -> None:
        captured = set(macos_excel._MAC_WORKBOOK_BLOCKS)
        refused = set(macos_excel._MAC_BLOCK_REFUSALS)
        self.assertEqual(captured | refused, set(workbook_case_schema.FEATURE_BLOCKS))
        self.assertFalse(captured & refused)

    def test_a_roundtrip_only_case_is_refused(self) -> None:
        with self.assertRaisesRegex(RuntimeError, r"round-trip.*roundtrip goldens.*'rt'"):
            self.oracle.run_workbook_case({"id": "rt", "sheets": {}, "roundtrip": self._ROUNDTRIP})

    def test_a_captured_block_beside_a_refused_one_refuses_the_case(self) -> None:
        case = {"id": "mix", "sheets": {}, "print": {"sheet": "Sheet1"}, "roundtrip": self._ROUNDTRIP}
        with self.assertRaisesRegex(RuntimeError, r"roundtrip goldens.*'mix'"):
            self.oracle.run_workbook_case(case)
        self.assertEqual(self.printed, [])

    def test_two_refused_blocks_are_both_named(self) -> None:
        case = {"id": "pr", "sheets": {}, "pivot": {}, "roundtrip": self._ROUNDTRIP}
        with self.assertRaisesRegex(RuntimeError, r"PivotTable.*round-trip.*pivot/roundtrip goldens"):
            self.oracle.run_workbook_case(case)

    def test_the_driver_loads_as_a_top_level_module(self) -> None:
        # tools/oracle/driver.py and tools/dev/xlsb_func_id_harvest.py import `drivers.macos_excel` this way.
        oracle_dir = str(Path(macos_excel.__file__).resolve().parent.parent)
        code = f"import sys; sys.path.insert(0, {oracle_dir!r}); from drivers.macos_excel import ExcelOracle"
        done = subprocess.run([sys.executable, "-I", "-c", code], capture_output=True, text=True, check=False)
        self.assertEqual(done.returncode, 0, done.stderr)

    def test_a_print_case_is_captured_and_a_no_feature_case_is_empty(self) -> None:
        self.assertEqual(self.oracle.run_workbook_case({"id": "p", "sheets": {}, "print": {"sheet": "Sheet1"}}), {})
        self.assertEqual(self.printed, ["p"])
        self.assertEqual(self.oracle.run_workbook_case({"id": "smoke", "sheets": {}}), {})
        self.assertEqual(self.printed, ["p"])


class _AlertApp:
    def __init__(self):
        self.display_alerts = True


class AlertsOffTest(unittest.TestCase):
    def test_turns_alerts_back_on_when_the_block_exits_or_raises(self):
        app = _AlertApp()
        with alerts_off(app):
            self.assertFalse(app.display_alerts)
        self.assertTrue(app.display_alerts)
        with self.assertRaises(RuntimeError), alerts_off(app):
            raise RuntimeError("capture failed")
        self.assertTrue(app.display_alerts)

    def test_drivers_turn_alerts_back_on_before_quitting(self):
        for cls in (macos_excel.ExcelOracle, windows_excel.WindowsExcelOracle):
            with self.subTest(driver=cls.__name__):
                app = _AlertApp()
                seen_at_quit = []
                app.quit = lambda app=app, seen=seen_at_quit: seen.append(app.display_alerts)
                oracle = object.__new__(cls)
                oracle._app = app
                oracle._alerts = ExitStack()
                oracle._alerts.enter_context(alerts_off(app))
                self.assertFalse(app.display_alerts)
                oracle.close()
                self.assertEqual(seen_at_quit, [True])


if __name__ == "__main__":
    unittest.main()
